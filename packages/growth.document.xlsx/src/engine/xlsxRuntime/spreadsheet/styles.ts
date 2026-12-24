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
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import { xlsxCellControlLookup } from './cellControls.js';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { readFileSync } from 'node:fs';
import { extendedNumberFormat, layoutBoolean, onLayoutAttribute } from './layoutAttributes.js';
import { readControlStyles } from './controlStyles.js';
import { styleNamespaces } from './featurePropertyBags.js';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxStyleColor as parseColor, parseXlsxArgb, XLSX_INDEXED_COLORS } from './styleColor.js';
import { applyXlsxColorTint, resolveXlsxThemeColor } from './theme.js';
import { parseXlsxNumberFormat, xlsxNumberFormatCode } from './numberFormat.js';

const STYLE_CHILD_ORDER = new Map([
    ['numFmts', 0], ['fonts', 1], ['fills', 2], ['borders', 3], ['cellStyleXfs', 4],
    ['cellXfs', 5], ['cellStyles', 6], ['dxfs', 7], ['tableStyles', 8], ['colors', 9], ['extLst', 10],
]);
const BORDER_SIDES = Object.freeze(['start', 'end', 'left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'] as const);
type Theme = import('./theme.js').Theme;
export type Color = ReturnType<typeof parseColor> & {rgb?:string};
export type StyleResources = {styles: StylesModel;theme?:Theme};
type Colors = ReturnType<typeof parseColors>;
export type Side = typeof BORDER_SIDES[number];
type Edge = {style?:string;color?:Color};
export type Border = {diagonalUp:boolean;diagonalDown:boolean;outline:boolean}&Partial<Record<Side,Edge>>;
export type Font = ReturnType<typeof parseFont> & {color?:Color} & Partial<Record<'bold'|'italic'|'strike'|'outline'|'shadow'|'condense'|'extend',boolean>>;
export type Fill = {kind:'pattern'|'gradient';pattern?:string;foreground?:Color;background?:Color;type?:string;
    degree?:number;left?:number;right?:number;top?:number;bottom?:number;stops?:readonly {position:number;color:Color}[]};
type Inheritance = {applyNumberFormat?:boolean;applyFont?:boolean;applyFill?:boolean;
    applyBorder?:boolean;applyAlignment?:boolean;applyProtection?:boolean};
export type Format = ReturnType<typeof parseFormat> & {cellControl?:import('./cellControls.js').CellControl};
type NamedStyle = ReturnType<typeof parseNamedStyle>;
type Differential = ReturnType<typeof parseDifferentialFormat> & {cellControl?:import('./cellControls.js').CellControl};
type Extension = NonNullable<ReturnType<typeof extendedNumberFormat>>;
type CountMismatch = (declared:number,actual:number,message:string)=>void;
type StyleIssue = {code:string; partPath:string; collection:string; message:string; severity?:string;
    sourceNodeId?:string; declared?:number;actual?:number; index?:number;attribute?:string;value?:number};
type TableStyle = ReturnType<typeof parseTableStyles>['styles'][number];
type ResourceLists = {
    fonts:readonly Font[];fills:readonly Fill[];borders:readonly Border[];
    cellStyleFormats:readonly Format[];cellFormats:readonly Format[];namedStyles:readonly NamedStyle[];
    differentialFormats:readonly Differential[];numberFormats:ReadonlyMap<number,string>;
    tableStyles:{styles:readonly TableStyle[];defaultPivotStyle?:string;defaultTableStyle?:string};
};
export type StylesModel = ResourceLists & {
    partPath?:string; numberFormatExtensions?:ReadonlyMap<number,Extension>;
    diagnostics?: readonly StyleIssue[]; invalidReferences?:ReadonlyMap<number, StyleIssue>;
    extensionCount:number; colors:Colors; controlStyles?:Readonly<ReturnType<typeof readControlStyles>>;
    knownFonts?:boolean;
};
type PresetCell = {name:string;builtinId:number;outlineLevel?:number;parent:Format;styles:StylesModel};
type PresetTable = TableStyle & {differentialFormats:readonly Differential[]};

export const XLSX_FONT_UNDERLINE_VALUES = Object.freeze(['single', 'double', 'singleAccounting', 'doubleAccounting', 'none']);
export const XLSX_FONT_VERTICAL_ALIGNMENT_VALUES = Object.freeze(['baseline', 'superscript', 'subscript']);
export const XLSX_FONT_SCHEME_VALUES = Object.freeze(['none', 'major', 'minor']);
export const XLSX_FILL_PATTERN_VALUES = Object.freeze([
    'none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical',
    'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical',
    'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625',
]);
export const XLSX_BORDER_STYLE_VALUES = Object.freeze([
    'none', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed',
    'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot',
]);
export const XLSX_HORIZONTAL_ALIGNMENT_VALUES = Object.freeze([
    'general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed',
]);
export const XLSX_VERTICAL_ALIGNMENT_VALUES = Object.freeze([
    'top', 'center', 'bottom', 'justify', 'distributed',
]);
export const XLSX_GRADIENT_TYPE_VALUES = Object.freeze(['linear', 'path']);

export function parseXlsxStylesModel(entries: OoxmlArchiveEntries, options: {validateLayout?:boolean} = {}) {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.styles;
    if (!partPath)
        return undefined;
    const sourceDocument = inspectXlsxPartTree(entries, partPath);
    const document = processMarkupCompatibility(sourceDocument, styleNamespaces,
        options.validateLayout ? { onExtensionAttribute: onLayoutAttribute } : undefined);
    const root = document.children.find((node) => node.kind === 'element');
    const namespaceUri = inspection.profile.spreadsheetml;
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'styleSheet')
        throw new Error(`XLSX style sheet root is invalid: ${partPath}`);
    return parseStyleSheet(root, namespaceUri, partPath,xlsxCellControlLookup(entries,inspection.parts.workbook));
}

function parseStyleSheet(root: OoxmlXmlElement, namespaceUri: string, partPath: string,lookupControl?: ReturnType<typeof xlsxCellControlLookup>) {
    const containers = new Map<string,OoxmlXmlElement>();
    let previousOrder = -1;
    for (const child of childOoxmlElements(root)) {
        if (child.name.namespaceUri !== namespaceUri)
            continue;
        const order = STYLE_CHILD_ORDER.get(child.name.localName);
        if (order === undefined)
            throw new Error(`Unsupported XLSX style sheet child: ${child.name.localName}`);
        if (order < previousOrder)
            throw new Error(`XLSX style sheet child order is invalid at ${child.name.localName}`);
        if (containers.has(child.name.localName))
            throw new Error(`Duplicate XLSX style sheet child: ${child.name.localName}`);
        previousOrder = order;
        containers.set(child.name.localName, child);
    }
    const numberFormatExtensions = new Map<number,Extension>();
    const numberFormats = parseNumberFormats(containers.get('numFmts'), namespaceUri, numberFormatExtensions);
    const fonts = parseCounted(containers.get('fonts'), namespaceUri, 'font', 'fonts', parseFont);
    const fills = parseCounted(containers.get('fills'), namespaceUri, 'fill', 'fills', parseFill);
    const borders = parseCounted(containers.get('borders'), namespaceUri, 'border', 'borders', parseBorder);
    const cellStyleFormats = parseCounted(containers.get('cellStyleXfs'), namespaceUri, 'xf', 'cellStyleXfs', parseFormat);
    // §18.8.10 indexes the actual xf records, not the count attribute.
    // Some External files append valid records without updating that attribute.
    // Never pad or truncate the table, or rewrite the source during a read.
    const diagnostics: StyleIssue[] = [];
    const cellFormats = parseCounted(containers.get('cellXfs'), namespaceUri, 'xf', 'cellXfs', (element,ns)=>{
        const control=lookupControl?.(element);
        return {...parseFormat(element,ns),...(control?{cellControl:control}:{})};
    },
        (declared, actual, message) => diagnostics.push(Object.freeze({
            code: 'XLSX_CELL_XFS_COUNT_MISMATCH', severity: 'warning', partPath,
            sourceNodeId: 'xlsx:part:' + partPath, collection: 'cellXfs', declared, actual, message,
        })));
    const namedStyles = parseCounted(containers.get('cellStyles'), namespaceUri, 'cellStyle', 'cellStyles', parseNamedStyle);
    const differentialFormats = parseCounted(containers.get('dxfs'), namespaceUri, 'dxf', 'dxfs', (element,ns)=>{
        const control=lookupControl?.(element);
        return {...parseDifferentialFormat(element,ns),...(control?{cellControl:control}:{})};
    });
    const tableStyles = parseTableStyles(containers.get('tableStyles'), namespaceUri);
    const controlStyles = readControlStyles(containers.get('extLst'), namespaceUri, tableStyles.styles, parseDifferentialFormat);
    const colors = parseColors(containers.get('colors'), namespaceUri);
    const invalidReferences = validateStyleResources({fonts, fills, borders, cellStyleFormats, cellFormats,
        namedStyles, differentialFormats, numberFormats, tableStyles}, partPath, diagnostics, containers, namespaceUri);
    const extensionList = containers.get('extLst');
    return Object.freeze({
        partPath,
        ...(diagnostics.length && { diagnostics: Object.freeze(diagnostics) }),
        ...(invalidReferences.size && { invalidReferences }),
        numberFormats,
        ...(numberFormatExtensions.size && { numberFormatExtensions }),
        ...layoutBoolean(containers.get('fonts'), 'knownFonts'),
        fonts,
        fills,
        borders,
        cellStyleFormats,
        cellFormats,
        namedStyles,
        differentialFormats,
        tableStyles,
        ...(controlStyles.length && { controlStyles: Object.freeze(controlStyles) }),
        colors,
        extensionCount: extensionList ? childOoxmlElements(extensionList).length : 0,
    });
}

let predefinedCells: Map<string,PresetCell>|undefined;
let predefinedTables: Map<string,PresetTable>|undefined;

function presetDocument(file: string) {
    const path = new URL(`../../../../assets/ooxml-styles/${file}`, import.meta.url);
    const document = parseOoxmlXml(readFileSync(path, 'utf8').replace(/^\uFEFF/u, ''), file);
    const root = document.children.find(node => node.kind === 'element');
    if (!root) throw new Error(`Invalid built-in style document ${file}`);
    return root;
}

export function xlsxPresetCellStyles() {
    if (!predefinedCells) {
        const root = presetDocument('presetCellStyles.xml');
        predefinedCells = new Map(childOoxmlElements(root).flatMap(preset => {
            const sheet = childOoxmlElements(preset).find(node => node.name.localName === 'styleSheet');
            if (!sheet) return [];
            const styles = parseStyleSheet(sheet, sheet.name.namespaceUri, preset.name.localName);
            const key = preset.name.localName;
            const format = styles.namedStyles.find(style => (key === 'normal') === (style.name === 'Normal'));
            if (!format) return [];
            const parent = itemAt(styles.cellStyleFormats, format.xfId);
            const id = getOoxmlAttribute(preset, '', 'builtinId');
            const builtinId = key === 'heading1' ? 16 : key === 'accent3' ? 37 : Number(id);
            const name = ({ accent4: 'Accent4', accent1pct60: '60% - Accent1' })[key] ?? format.name;
            const level = /^(?:row|col)Level([1-7])$/u.exec(key)?.[1];
            return [[name.toLocaleLowerCase('und'), Object.freeze({ name, builtinId, ...optionalField('outlineLevel', level ? Number(level) : undefined), parent, styles })]];
        }));
    }
    return predefinedCells;
}

export function xlsxPresetTableStyles() {
    if (!predefinedTables) {
        const root = presetDocument('presetTableStyles.xml');
        predefinedTables = new Map(childOoxmlElements(root).flatMap(preset => {
            const style = parseTableStyles(firstOoxmlElement(preset, '', 'tableStyles'), '').styles[0];
            if (!style) return [];
            // The Annex G TableStyleLight14 descriptor declares ten formats and supplies nine referenced formats.
            const dxfs = firstOoxmlElement(preset, '', 'dxfs');
            if (!dxfs) throw new Error(`Invalid built-in table style ${style.name}`);
            const differentialFormats = childOoxmlElements(dxfs, '', 'dxf')
                .map((node, index) => Object.freeze({ index, ...parseDifferentialFormat(node, '') }));
            const basedAtOne = style.elements.some(item => item.dxfId === differentialFormats.length);
            const elements = style.elements.map(item => {
                if (item.dxfId === undefined) throw new Error(`Invalid built-in table style ${style.name}`);
                return Object.freeze({ ...item, dxfId: item.dxfId - Number(basedAtOne) });
            });
            if (elements.some(item => !differentialFormats[item.dxfId])) throw new Error(`Invalid built-in table style ${style.name}`);
            const name = preset.name.localName;
            return [[name.toLocaleLowerCase('und'), Object.freeze({ ...style, name, elements: Object.freeze(elements), differentialFormats })]];
        }));
    }
    return predefinedTables;
}

export function availableXlsxCellStyles(styles: StylesModel|undefined, theme: Theme) {
    const model = styles ?? defaultXlsxStylesModel();
    const source = model.namedStyles.filter((style) => style.name);
    const names = new Set(source.map((style) => style.name.toLocaleLowerCase('und')));
    const authored = source.map((style) => ({ ...style, preview: resolveStyleResources(model, theme,
        model.cellStyleFormats[style.xfId] ?? DEFAULT_FORMAT, 0, style) }));
    const presets = Array.from(xlsxPresetCellStyles()).filter(([name]) => !names.has(name))
        .map(([, style]) => ({ name: style.name, hidden: false, builtinId: style.builtinId,
            preview: resolveStyleResources(style.styles, theme, style.parent, 0) }));
    return [...authored, ...presets];
}

export function resolveXlsxTableStyle(styles: StylesModel, theme: Theme, name: string, pivot: boolean, native = false) {
    const fallback = pivot ? styles.tableStyles.defaultPivotStyle : styles.tableStyles.defaultTableStyle;
    for (const candidate of new Set([name, fallback].filter(Boolean))) {
        if(!candidate)continue;
        const key = candidate.toLocaleLowerCase('und');
        const local = styles.tableStyles.styles.find((style) => style.name.toLocaleLowerCase('und') === key && (pivot ? style.pivot : style.table));
        const preset = local ? undefined : xlsxPresetTableStyles().get(key);
        const definition = local ?? preset;
        if (!definition || (pivot ? !definition.pivot : !definition.table)) continue;
        const source = preset ? { ...styles, differentialFormats: preset.differentialFormats } : styles;
        return { name: definition.name, regions: Object.fromEntries(definition.elements.map((item) => [item.type, omitUndefined({
            size: Math.max(1, item.size ?? 1),
            format: item.dxfId === undefined ? Object.freeze({}) : native
                ? source.differentialFormats[item.dxfId] : resolveXlsxDifferentialFormat(source, theme, item.dxfId),
        })])) };
    }
    return undefined;
}

// Work with DXF components until the final projection. Table borders are the
// perimeter of a region; horizontal/vertical describe its internal edges.
// Native conversion needs theme references and tints, not computed CSS colors.
type TableStyleRegion = {size:number;format?:Differential};
type TableArea = {headerRowCount:number;totalsRowShown:boolean;totalsRowCount:number;pivot?:boolean;
    style?:{showColumnStripes?:boolean;showRowStripes?:boolean;showFirstColumn?:boolean;showLastColumn?:boolean;
        showRowHeaders?:boolean;showColumnHeaders?:boolean}};
type TableRange = {startRow:number;endRow:number;startColumn:number;endColumn:number};
export function tableStyleCascade(styles: StylesModel, area: TableArea, range:TableRange, regions: Record<string,TableStyleRegion>) {
    const {startRow, endRow, startColumn, endColumn} = range;
    const bodyStart = startRow + area.headerRowCount;
    const bodyEnd = endRow - (area.totalsRowShown ? area.totalsRowCount : 0);
    const flags = area.style ?? {};
    const normal = resolveXlsxCellFormat(styles, 0);
    const directFormats = new Map([[0,normal]]);
    const band = (axis: string, offset: number, remaining: number) => {
        const first = regions['first'+axis+'Stripe'];
        const second = regions['second'+axis+'Stripe'];
        const n = first?.size ?? 1, m = second?.size ?? 1;
        const position = offset % (n + m);
        return [position < n ? first : second, position === 0 || position === n,
            remaining === 0 || position === n-1 || position === n+m-1] as const;
    };
    return (row: number, column: number, styleIndex: number) => {
        const header = row < bodyStart, total = row > bodyEnd;
        const first = column === startColumn, last = column === endColumn;
        const top = row === startRow, bottom = row === endRow;
        const direct = directFormats.get(styleIndex) ?? resolveXlsxCellFormat(styles,styleIndex);
        directFormats.set(styleIndex,direct);
        const patch: {font?:Font;fill?:Fill;alignment?:NonNullable<Differential['alignment']>;border?:Partial<Border>} = {};
        function layer(region: TableStyleRegion | undefined, leftEdge: boolean, rightEdge: boolean, topEdge: boolean, bottomEdge: boolean) {
            const dxf = region?.format;
            if (!dxf) return;
            if (direct.fontId === normal.fontId && dxf.font) patch.font = {...patch.font,...dxf.font};
            if (direct.fillId === normal.fillId && dxf.fill) {
                const fill = dxf.fill;
                const foreground = fill.foreground ?? fill.background;
                if (foreground && fill.kind === 'pattern' && (fill.pattern==='solid'||fill.pattern==='none'))
                    patch.fill = {...fill,pattern:'solid',foreground};
                else if (fill.pattern !== 'none') patch.fill = fill;
            }
            if (!direct.alignment && dxf.alignment) patch.alignment = {...patch.alignment,...dxf.alignment};
            const b = dxf.border;
            if (!b || direct.borderId !== normal.borderId) return;
            const edge = (side: Side, entry:Edge|undefined) => {
                if (entry?.style) (patch.border ??= {})[side] = entry;
            };
            edge('left', leftEdge || area.pivot ? b.start ?? b.left : b.vertical);
            edge('right', rightEdge || area.pivot ? b.end ?? b.right : b.vertical);
            edge('top', topEdge || area.pivot ? b.top : b.horizontal);
            edge('bottom', bottomEdge || area.pivot ? b.bottom : b.horizontal);
        }
        layer(regions.wholeTable, first,last,top,bottom);
        if (!header && !total) {
            if (flags.showColumnStripes) {
                const [style,left,right] = band('Column',column-startColumn,endColumn-column);
                layer(style,left,right,row===bodyStart,row===bodyEnd);
            }
            if (flags.showRowStripes) {
                const [style,upper,lower] = band('Row',row-bodyStart,bodyEnd-row);
                layer(style,first,last,upper,lower);
            }
        }
        if (first && (flags.showFirstColumn || flags.showRowHeaders)) layer(regions.firstColumn,true,true,top,bottom);
        if (last && flags.showLastColumn) layer(regions.lastColumn,true,true,top,bottom);
        if (header && (!area.pivot || flags.showColumnHeaders)) layer(regions.headerRow,first,last,top,row===bodyStart-1);
        if (total) layer(regions.totalRow,first,last,row===bodyEnd+1,bottom);
        if (header && first) layer(regions.firstHeaderCell,true,true,true,true);
        if (header && last) layer(regions.lastHeaderCell,true,true,true,true);
        if (total && first) layer(regions.firstTotalCell,true,true,true,true);
        if (total && last) layer(regions.lastTotalCell,true,true,true,true);
        return patch;
    };
}

export function defaultXlsxStylesModel():StylesModel {
    return Object.freeze({
        numberFormats: Object.freeze(new Map<number,string>()),
        fonts: Object.freeze([DEFAULT_FONT]),
        fills: Object.freeze([DEFAULT_FILL, GRAY_125_FILL]),
        borders: Object.freeze([DEFAULT_BORDER]),
        cellStyleFormats: Object.freeze([DEFAULT_FORMAT]),
        cellFormats: Object.freeze([DEFAULT_FORMAT]),
        namedStyles: Object.freeze([{ name: 'Normal', xfId: 0, builtinId: 0, hidden: false, customBuiltin: false }]),
        differentialFormats: Object.freeze([]),
        tableStyles: Object.freeze({ styles: Object.freeze([]) }),
        colors: Object.freeze({ indexed: Object.freeze([]), mru: Object.freeze([]) }),
        extensionCount: 0,
    });
}

export function resolveXlsxStyle(styles: StylesModel|undefined, theme: Theme, styleIndex = 0) {
    const model = styles ?? defaultXlsxStylesModel();
    const combined = resolveXlsxCellFormat(model, styleIndex);
    const direct = model.cellFormats[styleIndex] ?? DEFAULT_FORMAT;
    const namedStyle = direct.xfId === undefined
        ? undefined
        : model.namedStyles.find(({ xfId }) => xfId === direct.xfId);
    return resolveStyleResources(model, theme, combined, styleIndex, namedStyle);
}

function resolveStyleResources(model: StylesModel, theme: Theme, combined: ReturnType<typeof mergeFormats> | Format, styleIndex: number, namedStyle?: NamedStyle) {
    const font = model.fonts[combined.fontId] ?? DEFAULT_FONT;
    const fill = model.fills[combined.fillId] ?? DEFAULT_FILL;
    const border = model.borders[combined.borderId] ?? DEFAULT_BORDER;
    return Object.freeze({
        styleIndex,
        ...(model.cellFormats[styleIndex]?.cellControl?{cellControl:model.cellFormats[styleIndex].cellControl}:{}),
        ...(namedStyle ? { namedStyle } : {}),
        font: resolveFont(font, theme, model.colors),
        fill: resolveFill(fill, theme, model.colors),
        border: resolveBorder(border, theme, model.colors),
        numberFormat: Object.freeze({ id: combined.numFmtId, code: xlsxNumberFormatCode(combined.numFmtId, model.numberFormats),
            ...model.numberFormatExtensions?.get(combined.numFmtId) }),
        alignment: Object.freeze({ ...DEFAULT_ALIGNMENT, ...combined.alignment }),
        protection: Object.freeze({ ...(combined.protection ?? DEFAULT_PROTECTION) }),
        quotePrefix: combined.quotePrefix,
        pivotButton: combined.pivotButton,
    });
}

export function resolveXlsxNormalFont(styles: StylesModel, theme: Theme) {
    const named = styles.namedStyles.find(({ builtinId }) => builtinId === 0)
        ?? styles.namedStyles.find(({ name }) => name.toLowerCase() === 'normal');
    const format = named ? styles.cellStyleFormats[named.xfId] : undefined;
    if (!format) return resolveXlsxStyle(styles, theme, 0).font;
    return resolveFont(styles.fonts[format.fontId] ?? DEFAULT_FONT, theme, styles.colors);
}

export function resolveXlsxCellFormat(styles: StylesModel|undefined, styleIndex = 0) {
    const model = styles ?? defaultXlsxStylesModel();
    if (!Number.isSafeInteger(styleIndex) || styleIndex < 0 || styleIndex >= model.cellFormats.length)
        throw new RangeError(`XLSX cell style index is outside the cellXfs table: ${styleIndex}`);
    const direct = model.cellFormats[styleIndex] ?? DEFAULT_FORMAT;
    const base = direct.xfId === undefined ? DEFAULT_FORMAT : model.cellStyleFormats[direct.xfId] ?? DEFAULT_FORMAT;
    return Object.freeze(mergeFormats(base, direct));
}

export function resolveXlsxDifferentialFormat(styles: StylesModel|undefined, theme: Theme, differentialFormatIndex: number) {
    const model = styles ?? defaultXlsxStylesModel();
    if (!Number.isSafeInteger(differentialFormatIndex) || differentialFormatIndex < 0
        || differentialFormatIndex >= model.differentialFormats.length) {
        throw new RangeError(`XLSX differential style index is outside the dxfs table: ${differentialFormatIndex}`);
    }
    const format = itemAt(model.differentialFormats, differentialFormatIndex);
    return Object.freeze({
        ...(format.cellControl ? { cellControl: format.cellControl } : {}),
        ...(format.font ? { font: resolveDifferentialFont(format.font, theme, model.colors) } : {}),
        ...(format.fill ? { fill: resolveFill(format.fill, theme, model.colors) } : {}),
        ...(format.border ? { border: resolveBorder(format.border, theme, model.colors) } : {}),
        ...(format.numberFormat ? { numberFormat: Object.freeze({ ...format.numberFormat }) } : {}),
        ...(format.alignment ? { alignment: Object.freeze({ ...format.alignment }) } : {}),
        ...(format.protection ? { protection: Object.freeze({ ...format.protection }) } : {}),
    });
}

function parseNumberFormats(container: OoxmlXmlElement|undefined, namespaceUri: string, extensions: Map<number, Extension>) {
    const formats = new Map<number,string>();
    for (const element of countedChildren(container, namespaceUri, 'numFmt', 'numFmts')) {
        const id = requiredUnsigned(element, 'numFmtId', 'number format id', 0xFFFF_FFFF);
        const code = getOoxmlAttribute(element, '', 'formatCode');
        if (code === undefined || code.length > 255)
            throw new Error(`XLSX number format code is missing or too long for ${id}`);
        parseXlsxNumberFormat(code);
        if (formats.has(id))
            throw new Error(`Duplicate XLSX number format id: ${id}`);
        const extension = extendedNumberFormat(element, code);
        if (extension) {
            parseXlsxNumberFormat(extension.formatCode16);
            extensions.set(id, extension);
        }
        formats.set(id, extension?.formatCode16 ?? code);
    }
    return Object.freeze(formats);
}

function parseCounted<T>(container: OoxmlXmlElement | undefined, namespaceUri: string, childName: string, label: string, parser: (node:OoxmlXmlElement,ns:string)=>T, onCountMismatch?: CountMismatch) {
    const children = countedChildren(container, namespaceUri, childName, label, onCountMismatch);
    return Object.freeze(children.map((child, index) => Object.freeze({ index, ...parser(child, namespaceUri) })));
}

function countedChildren(container: OoxmlXmlElement | undefined, namespaceUri: string, childName: string, label: string, onCountMismatch?: CountMismatch) {
    if (!container)
        return [];
    const children = childOoxmlElements(container);
    if (!children.length && ['cellXfs','cellStyleXfs','cellStyles'].includes(label))
        throw new Error('XLSX ' + label + ' requires at least one ' + childName);
    if (children.some(({ name }) => name.namespaceUri !== namespaceUri || name.localName !== childName))
        throw new Error(`XLSX ${label} contains an unsupported child`);
    const count = getOoxmlAttribute(container, undefined, 'count');
    if (count !== undefined && parseUnsigned(count, `${label} count`, 0xFFFF_FFFF) !== children.length) {
        const message = `XLSX ${label} count ${count} does not match ${children.length} ${childName} elements`;
        if (!onCountMismatch) throw new Error(message);
        onCountMismatch(Number(count), children.length, message);
    }
    return children;
}

function parseFont(element: OoxmlXmlElement, namespaceUri: string, sparse=false) {
    const values = uniqueChildren(element, namespaceUri, 'font');
    const uNode = values.get('u');
    const vertAlignNode = values.get('vertAlign');
    const szNode = values.get('sz');
    const colorNode = values.get('color');
    const nameNode = values.get('name');
    const familyNode = values.get('family');
    const charsetNode = values.get('charset');
    const schemeNode = values.get('scheme');
    const toggles = Object.fromEntries(([['bold','b'], ['italic','i'], ['strike','strike'], ['outline','outline'],
        ['shadow','shadow'], ['condense','condense'], ['extend','extend']] as const).filter(([, child]) => sparse !== true || values.has(child))
        .map(([property, child]) => [property, booleanChild(values.get(child), true)]));
    return {
        ...layoutBoolean(element, 'knownFonts'),
        ...toggles,
        ...(uNode ? { underline: enumeratedValue(valueAttribute(uNode) ?? 'single', XLSX_FONT_UNDERLINE_VALUES, 'font underline') } : {}),
        ...(vertAlignNode ? { verticalAlignment: enumeratedValue(requiredValue(vertAlignNode, 'font vertical alignment'), XLSX_FONT_VERTICAL_ALIGNMENT_VALUES, 'font vertical alignment') } : {}),
        ...(szNode ? { size: finiteAttribute(szNode, 'val', 'font size', 1, 409) } : {}),
        ...(colorNode ? { color: parseColor(colorNode, 'font color') } : {}),
        ...(nameNode ? { name: requiredValue(nameNode, 'font name') } : {}),
        ...(familyNode ? { family: requiredUnsigned(familyNode, 'val', 'font family', 14) } : {}),
        ...(charsetNode ? { charset: requiredUnsigned(charsetNode, 'val', 'font charset', 255) } : {}),
        ...(schemeNode ? { scheme: enumeratedValue(requiredValue(schemeNode, 'font scheme'), XLSX_FONT_SCHEME_VALUES, 'font scheme') } : {}),
    };
}

function parseFill(element: OoxmlXmlParent, namespaceUri: string):Fill {
    const children = childOoxmlElements(element, namespaceUri);
    // Both arms of CT_Fill's choice are optional.
    if (!children.length) return DEFAULT_FILL;
    if (children.length !== 1 || !['patternFill', 'gradientFill'].includes(itemAt(children, 0).name.localName))
        throw new Error('XLSX fill must contain exactly one patternFill or gradientFill');
    const fill = itemAt(children, 0);
    if (fill.name.localName === 'patternFill') {
        const pattern = enumeratedValue(getOoxmlAttribute(fill, undefined, 'patternType') ?? 'none', XLSX_FILL_PATTERN_VALUES, 'fill pattern');
        const [foreground, background] = orderedPair(fill, namespaceUri, 'fgColor', 'bgColor');
        return {
            kind: 'pattern', pattern,
            ...(foreground ? { foreground: parseColor(foreground, 'fill foreground') } : {}),
            ...(background ? { background: parseColor(background, 'fill background') } : {}),
        };
    }
    if (childOoxmlElements(fill, namespaceUri).some(child => child.name.localName !== 'stop'))
        throw new Error('XLSX gradient fill requires stop elements');
    const stops = childOoxmlElements(fill, namespaceUri, 'stop').map((stop) => {
        const colors = childOoxmlElements(stop, namespaceUri);
        if (colors.length !== 1 || itemAt(colors, 0).name.localName !== 'color')
            throw new Error('XLSX gradient stop must contain exactly one color');
        return Object.freeze({ position: finiteAttribute(stop, 'position', 'gradient stop position', 0, 1), color: parseColor(itemAt(colors, 0), 'gradient stop') });
    });
    return {
        kind: 'gradient', type: enumeratedValue(getOoxmlAttribute(fill, undefined, 'type') ?? 'linear', XLSX_GRADIENT_TYPE_VALUES, 'gradient fill type'),
        degree: optionalFiniteAttribute(fill, 'degree', 'gradient degree') ?? 0,
        left: optionalFiniteAttribute(fill, 'left', 'gradient left', 0, 1) ?? 0, right: optionalFiniteAttribute(fill, 'right', 'gradient right', 0, 1) ?? 0,
        top: optionalFiniteAttribute(fill, 'top', 'gradient top', 0, 1) ?? 0, bottom: optionalFiniteAttribute(fill, 'bottom', 'gradient bottom', 0, 1) ?? 0,
        stops: Object.freeze(stops),
    };
}

function parseBorder(element: OoxmlXmlElement, namespaceUri: string) {
    const values = uniqueChildren(element, namespaceUri, 'border');
    const border:Border = {
        diagonalUp: booleanAttribute(element, 'diagonalUp', false), diagonalDown: booleanAttribute(element, 'diagonalDown', false),
        outline: booleanAttribute(element, 'outline', true),
    };
    for (const side of BORDER_SIDES) {
        const item = values.get(side);
        if (!item)
            continue;
        const color = firstOoxmlElement(item, namespaceUri, 'color');
        border[side] = Object.freeze({
            ...(getOoxmlAttribute(item, undefined, 'style') ? { style: enumeratedValue(getOoxmlAttribute(item, undefined, 'style'), XLSX_BORDER_STYLE_VALUES, `border ${side} style`) } : {}),
            ...(color ? { color: parseColor(color, `border ${side}`) } : {}),
        });
    }
    return border;
}

function parseFormat(element: OoxmlXmlElement, namespaceUri: string) {
    const inheritance:Inheritance={
        ...optionalBooleanProperty(element, 'applyNumberFormat'), ...optionalBooleanProperty(element, 'applyFont'),
        ...optionalBooleanProperty(element, 'applyFill'), ...optionalBooleanProperty(element, 'applyBorder'),
        ...optionalBooleanProperty(element, 'applyAlignment'), ...optionalBooleanProperty(element, 'applyProtection'),
    };
    const alignmentElements = childOoxmlElements(element, namespaceUri, 'alignment');
    const protectionElements = childOoxmlElements(element, namespaceUri, 'protection');
    let previous = -1;
    for (const child of childOoxmlElements(element, namespaceUri)) {
        const order = ['alignment','protection','extLst'].indexOf(child.name.localName);
        if (order <= previous) throw new Error('XLSX xf contains a duplicate, unsupported or misplaced ' + child.name.localName);
        previous = order;
    }
    return {
        numFmtId: unsignedAttribute(element, 'numFmtId', 'xf numFmtId', 0xFFFF_FFFF, 0),
        fontId: unsignedAttribute(element, 'fontId', 'xf fontId', 0xFFFF_FFFF, 0),
        fillId: unsignedAttribute(element, 'fillId', 'xf fillId', 0xFFFF_FFFF, 0),
        borderId: unsignedAttribute(element, 'borderId', 'xf borderId', 0xFFFF_FFFF, 0),
        ...(getOoxmlAttribute(element, undefined, 'xfId') !== undefined ? { xfId: unsignedAttribute(element, 'xfId', 'xf xfId', 0xFFFF_FFFF) } : {}),
        ...inheritance,
        quotePrefix: booleanAttribute(element, 'quotePrefix', false), pivotButton: booleanAttribute(element, 'pivotButton', false),
        ...(alignmentElements[0] ? { alignment: parseAlignment(alignmentElements[0]) } : {}),
        ...(protectionElements[0] ? { protection: parseProtection(protectionElements[0]) } : {}),
    };
}

function parseAlignment(element: OoxmlXmlElement) {
    if (childOoxmlElements(element).length) throw new Error('XLSX alignment must be empty');
    const horizontal = getOoxmlAttribute(element, undefined, 'horizontal') === undefined ? undefined
        : enumeratedValue(getOoxmlAttribute(element, undefined, 'horizontal'), XLSX_HORIZONTAL_ALIGNMENT_VALUES, 'alignment horizontal');
    const vertical = getOoxmlAttribute(element, undefined, 'vertical') === undefined ? undefined
        : enumeratedValue(getOoxmlAttribute(element, undefined, 'vertical'), XLSX_VERTICAL_ALIGNMENT_VALUES, 'alignment vertical');
    const rawRotation = optionalUnsignedAttribute(element, 'textRotation', 'alignment text rotation', 255);
    const textRotation = rawRotation === undefined ? undefined : validateXlsxTextRotation(rawRotation);
    const indent = optionalUnsignedAttribute(element, 'indent', 'alignment indent', 250);
    const relativeIndent = optionalSignedAttribute(element, 'relativeIndent', 'alignment relative indent', -15, 15);
    const readingOrder = optionalUnsignedAttribute(element, 'readingOrder', 'alignment reading order', 2);
    return {
        ...(horizontal ? { horizontal } : {}), ...(vertical ? { vertical } : {}),
        ...(textRotation !== undefined ? { textRotation } : {}),
        wrapText: booleanAttribute(element, 'wrapText', false), shrinkToFit: booleanAttribute(element, 'shrinkToFit', false),
        justifyLastLine: booleanAttribute(element, 'justifyLastLine', false),
        ...(indent !== undefined ? { indent } : {}), ...(relativeIndent !== undefined ? { relativeIndent } : {}),
        ...(readingOrder !== undefined ? { readingOrder } : {}),
    };
}

function parseProtection(element: OoxmlXmlElement) {
    if (childOoxmlElements(element).length) throw new Error('XLSX protection must be empty');
    return { locked: booleanAttribute(element, 'locked', true), hidden: booleanAttribute(element, 'hidden', false) };
}

function parseNamedStyle(element: OoxmlXmlElement) {
    // CT_CellStyle requires xfId only. An unnamed entry can still be
    // referenced and must not turn into a selectable, invented style.
    const name = getOoxmlAttribute(element, undefined, 'name') ?? '';
    return {
        name, xfId: requiredUnsigned(element, 'xfId', 'named style xfId', 0xFFFF_FFFF),
        ...(getOoxmlAttribute(element, undefined, 'builtinId') !== undefined ? { builtinId: unsignedAttribute(element, 'builtinId', 'named style builtinId', 0xFFFF_FFFF) } : {}),
        ...(getOoxmlAttribute(element, undefined, 'iLevel') !== undefined ? { outlineLevel: unsignedAttribute(element, 'iLevel', 'named style outline level', 0xFFFF_FFFF) } : {}),
        hidden: booleanAttribute(element, 'hidden', false), customBuiltin: booleanAttribute(element, 'customBuiltin', false),
    };
}

export function parseDifferentialFormat(element: OoxmlXmlElement, namespaceUri: string) {
    const values = uniqueChildren(element, namespaceUri, 'dxf');
    const numFmtNode = values.get('numFmt');
    const fontNode = values.get('font');
    const fillNode = values.get('fill');
    const borderNode = values.get('border');
    const alignmentNode = values.get('alignment');
    const protectionNode = values.get('protection');
    const numberFormatCode = numFmtNode
        ? getOoxmlAttribute(numFmtNode, '', 'formatCode')
        : undefined;
    if (numFmtNode && numberFormatCode === undefined)
        throw new Error('XLSX dxf number format code is required');
    if (numberFormatCode !== undefined)
        parseXlsxNumberFormat(numberFormatCode);
    const extension = numFmtNode && numberFormatCode !== undefined ? extendedNumberFormat(numFmtNode, numberFormatCode) : undefined;
    if (extension) parseXlsxNumberFormat(extension.formatCode16);
    return {
        ...(fontNode ? { font: parseFont(fontNode, namespaceUri, true) } : {}),
        ...(fillNode ? { fill: parseFill(fillNode, namespaceUri) } : {}),
        ...(borderNode ? { border: parseBorder(borderNode, namespaceUri) } : {}),
        ...(numFmtNode ? { numberFormat: {
            id: requiredUnsigned(numFmtNode, 'numFmtId', 'dxf number format id', 0xFFFF_FFFF),
            ...optionalField('code', extension?.formatCode16 ?? numberFormatCode), ...extension,
        } } : {}),
        ...(alignmentNode ? { alignment: parseAlignment(alignmentNode) } : {}),
        ...(protectionNode ? { protection: parseProtection(protectionNode) } : {}),
    };
}

const tableRegionTypes = [
    'wholeTable', 'headerRow', 'totalRow', 'firstColumn', 'lastColumn',
    'firstRowStripe', 'secondRowStripe', 'firstColumnStripe', 'secondColumnStripe',
    'firstHeaderCell', 'lastHeaderCell', 'firstTotalCell', 'lastTotalCell',
    'firstSubtotalColumn', 'secondSubtotalColumn', 'thirdSubtotalColumn',
    'firstSubtotalRow', 'secondSubtotalRow', 'thirdSubtotalRow', 'blankRow',
    'firstColumnSubheading', 'secondColumnSubheading', 'thirdColumnSubheading',
    'firstRowSubheading', 'secondRowSubheading', 'thirdRowSubheading', 'pageFieldLabels', 'pageFieldValues',
];

function parseTableStyles(container: OoxmlXmlElement | undefined, namespaceUri: string) {
    if (!container)
        return Object.freeze({ styles: Object.freeze([]) });
    const styles = countedChildren(container, namespaceUri, 'tableStyle', 'tableStyles').map((style) => {
        const name = getOoxmlAttribute(style, undefined, 'name');
        if (!name)
            throw new Error('XLSX table style name is required');
        const elements = countedChildren(style, namespaceUri, 'tableStyleElement', 'table style ' + name).map(element => {
            const type = enumeratedValue(getOoxmlAttribute(element, '', 'type'), tableRegionTypes, 'table style region');
            const dxfId = optionalUnsignedAttribute(element, 'dxfId', 'table style dxfId', 0xFFFF_FFFF);
            const size = optionalUnsignedAttribute(element, 'size', 'table style size', 0xFFFF_FFFF);
            return Object.freeze({ type, ...(dxfId !== undefined && { dxfId }), ...(size !== undefined && { size }) });
        });
        return Object.freeze({ name, pivot: booleanAttribute(style, 'pivot', true), table: booleanAttribute(style, 'table', true), elements: Object.freeze(elements) });
    });
    const defaultTableStyle = getOoxmlAttribute(container, undefined, 'defaultTableStyle');
    const defaultPivotStyle = getOoxmlAttribute(container, undefined, 'defaultPivotStyle');
    return Object.freeze({
        ...(defaultTableStyle && { defaultTableStyle }),
        ...(defaultPivotStyle && { defaultPivotStyle }),
        styles: Object.freeze(styles),
    });
}

function orderedPair(parent: OoxmlXmlElement | undefined, namespaceUri: string, first: string, second: string) {
    const children = parent ? childOoxmlElements(parent, namespaceUri) : [];
    let index = 0;
    const take = (name: string) => children[index]?.name.localName === name ? children[index++] : undefined;
    const pair = [take(first), take(second)];
    if (index !== children.length)
        throw new Error(`XLSX ${parent?.name.localName} contains a duplicate, unsupported or misplaced ${itemAt(children, index).name.localName}`);
    return pair;
}

function parseColors(container: OoxmlXmlElement|undefined, namespaceUri: string) {
    if (!container)
        return Object.freeze({ indexed: Object.freeze([]), mru: Object.freeze([]) });
    const [indexed, mru] = orderedPair(container, namespaceUri, 'indexedColors', 'mruColors');
    function records(group: OoxmlXmlElement | undefined, childName: string) {
        if (!group) return [];
        const children = childOoxmlElements(group, namespaceUri);
        if (!children.length || children.some(node => node.name.localName !== childName))
            throw new Error(`XLSX ${group.name.localName} requires one or more ${childName} children`);
        return children;
    }
    return Object.freeze({
        indexed: Object.freeze(records(indexed, 'rgbColor').map(element => {
            if (childOoxmlElements(element).length)
                throw new Error('XLSX indexed color cannot contain child elements');
            return parseXlsxArgb(getOoxmlAttribute(element, undefined, 'rgb'), 'indexed color');
        })),
        mru: Object.freeze(records(mru, 'color').map(element => parseColor(element, 'MRU color'))),
    });
}

function validateStyleResources(model: ResourceLists & {cellStyleFormats:readonly (Format & {index:number})[];cellFormats:readonly (Format & {index:number})[]}, partPath: string, diagnostics: StyleIssue[], containers: Map<string, OoxmlXmlElement>, namespaceUri: string) {
    // A bad resource must not hide unrelated cells. Index the broken links
    // once, then attach the originating xf to every affected presentation.
    const base = new Map<number, StyleIssue>(), invalid = new Map<number, StyleIssue>();
    const resources = [['fontId', model.fonts], ['fillId', model.fills], ['borderId', model.borders],
        ['xfId', model.cellStyleFormats]] as const;
    for (const [collection, formats, target] of [['cellStyleXfs', model.cellStyleFormats, base],
        ['cellXfs', model.cellFormats, invalid]] as const) {
        // A missing resource table does not invalidate an xf that omits
        // that ID. Its resolved default of zero is not a stored reference.
        const container = containers.get(collection);
        const source = container && formats.length && resources.some(([, records]) => !records.length)
            ? childOoxmlElements(container, namespaceUri, 'xf') : undefined;
        for (const format of formats) {
            const report = (attribute: typeof resources[number][0] | 'numFmtId') => {
                const value = format[attribute];
                const issue = Object.freeze({code:'XLSX_INVALID_STYLE_REFERENCE', partPath,
                    collection, index:format.index, attribute, ...optionalField('value', value),
                    message:collection + '[' + format.index + ']/@' + attribute + ' references missing resource ' + value});
                diagnostics.push(issue);
                if (!target.has(format.index)) target.set(format.index, issue);
            };
            for (const [attribute, records] of resources) {
                const resourceId = format[attribute];
                if (resourceId === undefined || resourceId < records.length) continue;
                if (!records.length && getOoxmlAttribute(source?.[format.index], '', attribute) === undefined) continue;
                report(attribute);
            }
            // IDs below 164 are reserved for built-in and locale formats.
            if (format.numFmtId >= 164 && !model.numberFormats.has(format.numFmtId)) report('numFmtId');
            const inherited = format.xfId === undefined ? undefined : base.get(format.xfId);
            if (target === invalid && !target.has(format.index) && inherited) target.set(format.index, inherited);
        }
    }
    // Styles are referenced by xfId. Some producers give distinct entries the same name.
    for (const style of model.namedStyles) {
        assertIndex(style.xfId, model.cellStyleFormats.length, 'named style xfId');
    }
    for (const style of model.tableStyles.styles) {
        for (const element of style.elements)
            if (element.dxfId !== undefined) assertIndex(element.dxfId, model.differentialFormats.length, 'table style dxfId');
    }
    return invalid;
}

function mergeFormats(base: Format, direct: Format) {
    const inherited = <K extends keyof Format>(property: K, applyProperty: keyof Format) => (
        direct[applyProperty] === false
            ? base[property]
            : direct[property] ?? base[property]
    );
    return {
        numFmtId: inherited('numFmtId', 'applyNumberFormat') ?? 0,
        fontId: inherited('fontId', 'applyFont') ?? 0,
        fillId: inherited('fillId', 'applyFill') ?? 0,
        borderId: inherited('borderId', 'applyBorder') ?? 0,
        alignment: inherited('alignment', 'applyAlignment'),
        protection: inherited('protection', 'applyProtection'),
        quotePrefix: direct.quotePrefix ?? base.quotePrefix ?? false,
        pivotButton: direct.pivotButton ?? base.pivotButton ?? false,
    };
}

export function validateXlsxTextRotation(value: number) {
    if (!Number.isSafeInteger(value) || value < 0 || (value > 180 && value !== 255))
        throw new RangeError(`Invalid XLSX alignment text rotation: ${value}`);
    return value;
}

export function resolveFont(font: Font, theme: Theme, colors: Colors) {
    const name = schemeTypeface(font, theme) || font.name || 'Calibri';
    return Object.freeze({ ...font, name, color: resolveColor(font.color ?? { kind: 'theme', index: 1 }, theme, colors) });
}

export function resolveDifferentialFont(font: Font, theme: Theme, colors: Colors) {
    const resolved = { ...font };
    if (font.name || font.scheme) {
        const name = schemeTypeface(font, theme) || font.name;
        if (name !== undefined) resolved.name = name;
    }
    if (font.color)
        resolved.color = resolveColor(font.color, theme, colors);
    return Object.freeze(resolved);
}

// In an East Asian workbook even the Normal style can carry a scheme.
// Its charset selects the corresponding script in the theme's font collection.
const eastAsianScripts:Record<number,string> = { 128: 'Jpan', 129: 'Hang', 134: 'Hans', 136: 'Hant' };

function schemeTypeface(font: Font, theme: Theme) {
    const { scheme, charset } = font;
    if (scheme !== 'major' && scheme !== 'minor') return undefined;
    const collection = theme?.fonts?.[scheme];
    const script = charset===undefined?undefined:eastAsianScripts[charset];
    if (script) return collection?.scripts?.[script] || collection?.eastAsian || font.name || collection?.latin;
    return collection?.latin;
}

function resolveFill(fill: Fill, theme: Theme, colors: Colors) {
    return Object.freeze({ ...fill,
        ...(fill.foreground ? { foreground: resolveColor(fill.foreground, theme, colors) } : {}),
        ...(fill.background ? { background: resolveColor(fill.background, theme, colors) } : {}),
        ...(fill.stops ? { stops: Object.freeze(fill.stops.map((stop) => Object.freeze({ ...stop, color: resolveColor(stop.color, theme, colors) }))) } : {}),
    });
}

function resolveBorder(border: Border, theme: Theme, colors: Colors) {
    const resolved = { ...border };
    for (const side of BORDER_SIDES) {
        if (border[side])
            resolved[side] = Object.freeze({ ...border[side], ...(border[side].color ? { color: resolveColor(border[side].color, theme, colors) } : {}) });
    }
    return Object.freeze(resolved);
}

function resolveColor(color: Color, theme: Theme, colors: Colors | undefined) {
    if (color.kind === 'rgb')
        return Object.freeze({ ...color, rgb: color.tint ? applyXlsxColorTint(color.rgb, color.tint) : color.rgb });
    if (color.kind === 'theme') {
        const resolved = resolveXlsxThemeColor(theme, color.index, color.tint ?? 0);
        return Object.freeze({ ...color, ...resolved, kind: 'theme', themeKind: 'kind' in resolved?resolved.kind:undefined });
    }
    if (color.kind === 'indexed') {
        const entry = colors?.indexed?.[color.index] ?? XLSX_INDEXED_COLORS[color.index];
        // Legacy palettes use 00 as the leading byte, even for black and white.
        // Keep the source ARGB in styles.colors and resolve it to visible ink here.
        const rgb = entry?.replace(/^00/u, 'FF') ?? (color.index === 65 ? 'FFFFFFFF' : 'FF000000');
        return Object.freeze({ ...color, rgb: color.tint ? applyXlsxColorTint(rgb, color.tint) : rgb, unresolved: entry === undefined });
    }
    return Object.freeze({ ...color, rgb: color.tint ? applyXlsxColorTint('FF000000', color.tint) : 'FF000000' });
}

export { parseColor as parseXlsxStyleColor, resolveColor as resolveXlsxStyleColor };

function uniqueChildren(element: OoxmlXmlParent, namespaceUri: string, label: string) {
    const map = new Map<string,OoxmlXmlElement>();
    for (const child of childOoxmlElements(element)) {
        if (child.name.namespaceUri !== namespaceUri)
            continue;
        if (map.has(child.name.localName))
            throw new Error(`Duplicate XLSX ${label} child: ${child.name.localName}`);
        map.set(child.name.localName, child);
    }
    return map;
}

function booleanChild(element: OoxmlXmlElement|undefined, fallback: boolean) {
    if (!element)
        return false;
    const val = valueAttribute(element)?.trim();
    if (val === undefined) return fallback;
    if (val === 'true' || val === '1') return true;
    if (val === 'false' || val === '0') return false;
    throw new Error(`XLSX font ${element.name.localName} val must be a boolean`);
}

function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        return fallback;
    if (['1', 'true', 'on'].includes(value))
        return true;
    if (['0', 'false', 'off'].includes(value))
        return false;
    throw new Error(`XLSX boolean ${name} is invalid: ${value}`);
}

function optionalBooleanProperty(element: OoxmlXmlElement, name: string) {
    return getOoxmlAttribute(element, undefined, name) === undefined
        ? {}
        : { [name]: booleanAttribute(element, name, false) };
}

function requiredValue(element: OoxmlXmlElement, label: string) {
    const value = valueAttribute(element);
    if (value === undefined)
        throw new Error(`XLSX ${label} val is required`);
    return value;
}

function valueAttribute(element: OoxmlXmlElement | undefined): string | undefined {
    return getOoxmlAttribute(element, undefined, 'val');
}

function enumeratedValue(value: string | undefined, allowed: readonly string[], label: string) {
    if (value===undefined || !allowed.includes(value))
        throw new Error(`XLSX ${label} is invalid: ${value}`);
    return value;
}

function requiredUnsigned(element: OoxmlXmlElement, name: string, label: string, maximum: number): number {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        throw new Error(`XLSX ${label} is required`);
    return parseUnsigned(value, label, maximum);
}

function unsignedAttribute(element: OoxmlXmlElement, name: string, label: string, maximum: number, fallback?: number): number {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value !== undefined) return parseUnsigned(value, label, maximum);
    if (fallback === undefined) throw new Error(`Missing XLSX ${label}`);
    return fallback;
}

function optionalUnsignedAttribute(element: OoxmlXmlElement, name: string, label: string, maximum: number): number | undefined {
    const value = getOoxmlAttribute(element, undefined, name);
    return value === undefined ? undefined : parseUnsigned(value, label, maximum);
}

function parseUnsigned(value: string, label: string, maximum: number): number {
    if (!/^(?:[+]?\d+|-0+)$/u.test(value.trim()))
        throw new Error(`XLSX ${label} must be an unsigned integer: ${value}`);
    const parsed = Number(value) || 0;
    if (!Number.isSafeInteger(parsed) || parsed > maximum)
        throw new RangeError(`XLSX ${label} exceeds ${maximum}: ${value}`);
    return parsed;
}

function optionalSignedAttribute(element: OoxmlXmlElement, name: string, label: string, minimum: number, maximum: number) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        return undefined;
    if (!/^-?\d+$/u.test(value))
        throw new Error(`XLSX ${label} must be an integer: ${value}`);
    const parsed = Number(value);
    if (!Number.isSafeInteger(parsed) || parsed < minimum || parsed > maximum)
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    return parsed;
}

function finiteAttribute(element: OoxmlXmlElement, name: string, label: string, minimum: number, maximum: number) {
    const value = optionalFiniteAttribute(element, name, label, minimum, maximum);
    if (value === undefined)
        throw new Error(`XLSX ${label} is required`);
    return value;
}

function optionalFiniteAttribute(element: OoxmlXmlElement | undefined, name: string, label: string, minimum = -Number.MAX_VALUE, maximum = Number.MAX_VALUE) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        return undefined;
    const parsed = Number(value);
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(value.trim()) || !Number.isFinite(parsed) || parsed < minimum || parsed > maximum)
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    return parsed;
}

function assertIndex(value: number, length: number, label: string) {
    if (!Number.isSafeInteger(value) || value < 0 || value >= length)
        throw new RangeError(`XLSX ${label} ${value} is outside 0:${Math.max(0, length - 1)}`);
}

const DEFAULT_FONT:Font = Object.freeze({ bold: false, italic: false, strike: false, outline: false, shadow: false, condense: false, extend: false, size: 11, name: 'Calibri', scheme: 'minor' });
const DEFAULT_FILL = Object.freeze({ kind: 'pattern', pattern: 'none' });
const GRAY_125_FILL = Object.freeze({ kind: 'pattern', pattern: 'gray125' });
const DEFAULT_BORDER:Border = Object.freeze({ diagonalUp: false, diagonalDown: false, outline: true });
// The ISO schema's readingOrder default is not a valid unsignedInt. Keep
// omission distinct from an explicitly supplied contextual reading order.
const DEFAULT_ALIGNMENT = Object.freeze({ horizontal:'general', vertical:'bottom', textRotation:0,
    indent:0, relativeIndent:0, wrapText:false, shrinkToFit:false, justifyLastLine:false });
const DEFAULT_PROTECTION = Object.freeze({ locked: true, hidden: false });
const DEFAULT_FORMAT:Format = Object.freeze({ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0, quotePrefix: false, pivotButton: false });
