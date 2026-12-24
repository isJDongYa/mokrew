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
import { omitUndefined, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  OfficeSpreadsheetConditionalFormattingRule, XlsxPhoneticProperties, XlsxRichValueModel,
  XlsxWorksheetCellModel,
} from './spreadsheetTypes.js';
// Pure cell presentation functions. Neither the renderer nor the archive
// reader is required to compute a style from an already bound AST.
import { xlsxDateTimeToSerial } from './dateSerial.js';
import { evaluateXlsxConditionalFormatting } from './dataSemantics.js';
import { localHyperlink } from './localHyperlink.js';
import { XLSX_INDEXED_COLORS } from './styleColor.js';
import { defaultXlsxStylesModel, resolveDifferentialFont, resolveFont } from './styles.js';
import type {Visual,Threshold,VisualColor} from './linkedDataBars.js';
import type {Scalar} from './dataSemantics.js';
import type {Fill,Font,Border,StyleResources} from './styles.js';
import type {OfficeSpreadsheetCell, XlsxRichStringModel, XlsxWorksheetHyperlinkModel} from './spreadsheetTypes.js';

export type Rule = Omit<OfficeSpreadsheetConditionalFormattingRule,'ranges'|'formulas'> & {
    ranges:readonly string[];formulas:readonly string[];
};
type ConditionalCell = Pick<OfficeSpreadsheetCell,'row'|'column'|'ref'|'textKind'> & {value?:unknown;rawValue?:unknown} & {
    conditionalFormatting?:Partial<ConditionalResult>;
};
type Differential = Record<string, string|number|boolean|undefined>;
type ConditionalResult = {
    ruleIds:string[];matchedRuleIds:string[];style:Differential;
    visuals:NonNullable<ReturnType<typeof conditionalVisualPresentation>>[];
};
type Formula = (expression:string)=>Scalar;
type TextStyle = ReturnType<typeof import('./styles.js').resolveXlsxStyle>;
type StylePatch = {font?:Font;fill?:Fill;alignment?:TextStyle['alignment']|Partial<TextStyle['alignment']>;border?:Partial<Border>};

export function previewConditionalVisual(visual:Visual) {
    return {
        ...visual,
        thresholds: visual.thresholds.map((threshold) => ({ ...threshold })),
        ...(visual.colors ? { colors: visual.colors.map((color) => ({ ...color })) } : {}),
        ...(visual.color ? { color: { ...visual.color } } : {}),
    };
}
export function conditionalCalendar(dateSystem: '1900' | '1904' | 'strict1900', date = new Date()) {
    const todaySerial=xlsxDateTimeToSerial({year:date.getFullYear(),month:date.getMonth()+1,day:date.getDate(),
        hour:0,minute:0,second:0,nanosecond:0},dateSystem);
    return {todaySerial,dateSystem};
}
export function applyConditionalFormattingToCells(rows: readonly {cells: readonly ConditionalCell[]}[], rules: readonly Rule[],
  formula?: (rule:Rule,cell:ConditionalCell,expression:string)=>Scalar, valueList?: (rule: Rule)=>readonly Scalar[],
  cellValue:(cell:ConditionalCell)=>Scalar = conditionalCellValue, dateSystem:import('./spreadsheetTypes.js').XlsxDateSystem='1900') {
    if (!rules.length) return;
    const cells = rows.flatMap(({ cells: rowCells }) => rowCells);
    const calendar=rules.some(rule=>rule.type==='timePeriod')?conditionalCalendar(dateSystem):undefined;
    const stopped = new Set<string>();
    const presentations = new Map<string,ConditionalResult>();
    for (const rule of rules) {
        if (!rule.type) continue;
        const ranges = rule.ranges.map(parseSpreadsheetRange).filter(range => range != null);
        const covered = cells.filter(cell => ranges.some(range => cell.row >= range.startRow && cell.row <= range.endRow
            && cell.column >= range.startColumn && cell.column <= range.endColumn));
        const values = valueList && (rule.visual || ['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type))
            ? valueList(rule) : covered.map(cellValue);
        const visualValues = rule.visual ? orderedVisualValues(values) : undefined;
        for (const cell of covered) {
            const value = cellValue(cell);
            const evaluateFormula = formula ? (expression: string) => formula(rule, cell, expression) : undefined;
            const visual = rule.visual ? conditionalVisualPresentation(rule.visual, value, visualValues, evaluateFormula) : undefined;
            const matches = visual !== undefined || evaluateXlsxConditionalFormatting(rule, value, { ...calendar, values, ...optionalField('evaluateFormula', evaluateFormula) });
            if (!matches) continue;
            const presentation:ConditionalResult = presentations.get(cell.ref) ?? { ruleIds: [], matchedRuleIds: [], style: {}, visuals: [] };
            presentation.matchedRuleIds.push(rule.id);
            presentations.set(cell.ref, presentation);
            if (stopped.has(cell.ref)) continue;
            presentation.ruleIds.push(rule.id);
            const incoming:Differential = rule.differentialStyle ? previewDifferentialStyle(rule.differentialStyle) : {};
            if (visual?.kind === 'colorScale') incoming.backgroundColor = visual.color;
            for (const [property, value] of Object.entries(incoming)) {
                if (!Object.hasOwn(presentation.style, property)) presentation.style[property] = value;
            }
            if (visual && !presentation.visuals.some((item) => item.kind === visual.kind)) presentation.visuals.push(visual);
            if (rule.stopIfTrue) stopped.add(cell.ref);
        }
    }
    for (const cell of cells) {
        const presentation = presentations.get(cell.ref);
        if (!presentation) continue;
        cell.conditionalFormatting = {
            ruleIds: presentation.ruleIds,
            matchedRuleIds: presentation.matchedRuleIds,
            ...(Object.keys(presentation.style).length ? { style: presentation.style } : {}),
            ...(presentation.visuals.length ? { visuals: presentation.visuals } : {}),
        };
    }
}
function conditionalCellValue(cell: ConditionalCell) {
    const value = cell.rawValue ?? cell.value;
    if (typeof value === 'number') return value;
    if ((cell.textKind === 'number' || cell.textKind === 'date') && typeof value === 'string' && value.trim() && Number.isFinite(Number(value))) {
        return Number(value);
    }
    if (typeof value==='string'||typeof value==='boolean'||value==null)return value;
    if (typeof value==='object'&&'kind' in value&&value.kind==='error')return {kind:'error'} as const;
    return undefined;
}
export function orderedVisualValues(values: readonly Scalar[]) {
    return values.filter((v):v is number=>typeof v==='number'&&Number.isFinite(v)).sort((left, right) => left - right);
}

export function conditionalVisualPresentation(visual:Visual, candidate:Scalar, sorted:number[]|undefined, evaluateFormula:Formula|undefined) {
    if (typeof candidate!=='number' || !Number.isFinite(candidate) || !sorted?.length)
        return undefined;
    const minimum = itemAt(sorted, 0);
    const maximum = itemAt(sorted,sorted.length-1);
    if (visual.kind === 'colorScale') {
        const thresholds = visual.thresholds.map((threshold) => conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula));
        const colors = (visual.colors ?? []).map(conditionalColor);
        if (!thresholds.every(threshold=>threshold!==undefined) || !colors.every(color=>color!==undefined))
            return undefined;
        const color = interpolatedConditionalColor(candidate, thresholds, colors);
        return color ? { kind: 'colorScale' as const, color } : undefined;
    }
    if (visual.kind === 'dataBar') {
        const low = conditionalThreshold(itemAt(visual.thresholds, 0), sorted, minimum, maximum, evaluateFormula);
        const high = conditionalThreshold(itemAt(visual.thresholds, 1), sorted, minimum, maximum, evaluateFormula);
        if (low === undefined || high === undefined)
            return undefined;
        const ratio = high === low ? 1 : clamp((candidate - low) / (high - low), 0, 1);
        const minLength = visual.minLength ?? 10;
        const maxLength = visual.maxLength ?? 90;
        return {
            kind: 'dataBar' as const, ...(visual.gradient===false&&{gradient:false}), percentage: round(minLength + ratio * (maxLength - minLength)),
            color: conditionalColor(visual.color) ?? '#4472C4', showValue: visual.showValue !== false,
        };
    }
    const thresholds = visual.thresholds.map((threshold) => conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula));
    if (!thresholds.every(threshold=>threshold!==undefined))
        return undefined;
    let iconIndex = 0;
    for (let index = 0; index < thresholds.length; index += 1) {
        const inclusive = itemAt(visual.thresholds, index).greaterThanOrEqual !== false;
        if (inclusive ? candidate >= itemAt(thresholds, index) : candidate > itemAt(thresholds, index))
            iconIndex = index;
    }
    if (visual.reverse)
        iconIndex = thresholds.length - iconIndex - 1;
    return {
        kind: 'iconSet' as const, iconSet: visual.iconSet, iconIndex, iconCount: thresholds.length,
        showValue: visual.showValue !== false,
    };
}
function conditionalThreshold(threshold:Threshold, sorted: number[], minimum: number, maximum: number, evaluateFormula:Formula|undefined) {
    if (threshold.type === 'min')
        return minimum;
    if (threshold.type === 'max')
        return maximum;
    const value = threshold.type === 'formula' && threshold.value!==undefined ? Number(evaluateFormula?.(threshold.value) ?? threshold.value) : Number(threshold.value);
    if (!Number.isFinite(value))
        return undefined;
    if (threshold.type === 'num' || threshold.type === 'formula')
        return value;
    if (threshold.type === 'percent')
        return minimum + (maximum - minimum) * value / 100;
    if (threshold.type === 'percentile') {
        const rank = clamp(value, 0, 100) / 100 * Math.max(0, sorted.length - 1);
        const lower = Math.floor(rank);
        const upper = Math.ceil(rank);
        return itemAt(sorted, lower) + (itemAt(sorted, upper) - itemAt(sorted, lower)) * (rank - lower);
    }
    return undefined;
}
function conditionalColor(color: VisualColor|undefined) {
    const rgb = color?.resolvedRgb ?? color?.rgb;
    if (rgb && /^[0-9A-F]{8}$/iu.test(rgb))
        return cssColor(rgb.toUpperCase());
    return undefined;
}
function interpolatedConditionalColor(value: number, thresholds:number[], colors:string[]) {
    if (value <= itemAt(thresholds, 0))
        return colors[0];
    if (value >= itemAt(thresholds,thresholds.length-1))
        return colors.at(-1);
    for (let index = 1; index < thresholds.length; index += 1) {
        if (value <= itemAt(thresholds, index)) {
            const span = itemAt(thresholds, index) - itemAt(thresholds, index - 1);
            const ratio = span === 0 ? 1 : (value - itemAt(thresholds, index - 1)) / span;
            return mixCssColors(itemAt(colors, index - 1), itemAt(colors, index), ratio);
        }
    }
    return colors.at(-1);
}
function mixCssColors(left: string, right: string, ratio: number) {
    const first = cssColorComponents(left);
    const second = cssColorComponents(right);
    if (!first || !second)
        return ratio < 0.5 ? left : right;
    const alpha = itemAt(first, 3) + (itemAt(second, 3) - itemAt(first, 3)) * ratio;
    const channels = [0, 1, 2].map((index) => Math.round(itemAt(first, index) + (itemAt(second, index) - itemAt(first, index)) * ratio));
    if (Math.abs(alpha - 1) < 0.0005)
        return `#${channels.map((channel) => channel.toString(16).padStart(2, '0')).join('').toUpperCase()}`;
    return `rgba(${channels.join(', ')}, ${round(alpha, 3)})`;
}
function cssColorComponents(value: string) {
    const hex = /^#([0-9A-F]{6})$/iu.exec(value);
    if (hex)
        return [0, 2, 4].map((offset) => Number.parseInt(hex[1]??''.slice(offset, offset + 2), 16)).concat(1);
    const rgba = /^rgba\((\d+), (\d+), (\d+), ([\d.]+)\)$/u.exec(value);
    return rgba ? [Number(rgba[1]), Number(rgba[2]), Number(rgba[3]), Number(rgba[4])] : undefined;
}
export function previewDifferentialStyle(style:StylePatch) {
    const output:Differential = {};
    if (style.font) {
        if (style.font.name !== undefined)
            output.fontFamily = style.font.name;
        if (style.font.size !== undefined)
            output.fontSize = style.font.size;
        if (style.font.bold !== undefined)
            output.fontWeight = style.font.bold ? 700 : 400;
        if (style.font.italic !== undefined)
            output.fontStyle = style.font.italic ? 'italic' : 'normal';
        if (style.font.color?.rgb)
            output.color = cssColor(style.font.color.rgb);
        if (style.font.underline !== undefined) {
            output.conditionalUnderline = style.font.underline;
            output.doubleUnderline = style.font.underline.startsWith('double');
        }
        if (style.font.strike !== undefined) output.conditionalStrike = style.font.strike;
    }
    const fill = style.fill?.foreground ?? style.fill?.background;
    if (style.fill?.kind === 'pattern') {
        if ((style.fill.pattern==='solid'||style.fill.pattern==='none') && fill?.rgb) {
            output.backgroundColor = cssColor(fill.rgb);
            output.backgroundImage = 'none';
        } else Object.assign(output, previewPattern(style.fill));
    }
    if (style.fill?.kind === 'gradient' && style.fill.stops?.length) output.backgroundImage = previewGradient(style.fill);
    if (style.alignment?.horizontal)
        output.textAlign = alignmentToCss(style.alignment.horizontal);
    if (style.alignment?.vertical)
        output.verticalAlign = style.alignment.vertical === 'center' ? 'middle' : style.alignment.vertical;
    if (style.border?.left?.style)
        output.borderLeft = previewBorder(style.border.left);
    if (style.border?.right?.style)
        output.borderRight = previewBorder(style.border.right);
    if (style.border?.top?.style)
        output.borderTop = previewBorder(style.border.top);
    if (style.border?.bottom?.style)
        output.borderBottom = previewBorder(style.border.bottom);
    return output;
}
function clamp(value: number, minimum: number, maximum: number) {
    return Math.min(maximum, Math.max(minimum, value));
}
function round(value: number, digits = 2) {
    const factor = 10 ** digits;
    return Math.round(value * factor) / factor;
}
export function previewTextDetails(cell: (Omit<XlsxWorksheetCellModel,'content'> & {content?:XlsxWorksheetCellModel['content']|{kind:'blank'}}) | undefined, sharedStrings:readonly XlsxRichStringModel[], phoneticProperties: XlsxPhoneticProperties | undefined, {styles,theme}:StyleResources = { styles: defaultXlsxStylesModel() }) {
    const content = cell?.content;
    if (!content || content.kind === 'blank') return { occupied: !!cell?.formula };
    const isText = ['inlineString', 'sharedString', 'formulaString'].includes(content.kind);
    const rich = content.kind === 'inlineString' ? content.value
        : content.kind === 'sharedString' ? sharedStrings[content.index] : undefined;
    // A rich value can have a valid display string and an OOXML #VALUE!
    // fallback for readers that do not understand its type.
    const data = cell.metadata?.richValue;
    const displaysText = content.kind === 'error' && content.code === '#VALUE!' && data && data.type !== '_error' &&
        (data.displayText !== undefined || typeof data.fallback?.value === 'string');
    const result = { occupied: true, textKind: isText || displaysText ? 'text' : content.kind };
    if (!rich) return result;
    const phonetic = rich.phoneticProperties ?? phoneticProperties;
    const font = phonetic && styles.fonts[phonetic.fontId];
    const readingStyle = font ? previewTextFont(resolveFont(font, theme, styles.colors)) : { fontSize: 6 };
    const pronunciations = cell.phonetic ? rich.phoneticRuns?.map(({ start, end, text }) => ({
        start, end, text, style: readingStyle, ...optionalField('alignment', phonetic?.alignment), ...optionalField('type', phonetic?.type),
    })) : undefined;
    if (rich.kind === 'rich' || pronunciations?.length) {
        const runs = rich.kind === 'rich' ? rich.runs.map(({ text, properties }) => ({
            text, ...(properties ? { style: previewTextFont(resolveDifferentialFont(omitUndefined({
                ...properties, name: properties.font, size: properties.fontSize,
                color: properties.color?.kind === 'rgb' ? { ...properties.color, rgb: properties.color.argb } : properties.color,
            }), theme, styles.colors)) } : {}),
        })) : [{ text: rich.text }];
        return {...result,richText:{ runs,...(pronunciations?.length ? {pronunciations}:{}) }};
    }
    return result;
}

function previewTextFont(font:Font) {
    return {
        ...(font.name ? { fontFamily: font.name } : {}),
        ...(font.size ? { fontSize: font.size } : {}),
        ...(font.bold !== undefined ? { fontWeight: font.bold ? 700 : 400 } : {}),
        ...(font.italic !== undefined ? { fontStyle: font.italic ? 'italic' : 'normal' } : {}),
        ...(font.color?.rgb ? { color: cssColor(font.color.rgb) } : {}),
        ...(font.underline !== undefined || font.strike !== undefined ? {
            textDecoration: [font.underline && font.underline !== 'none' ? 'underline' : '', font.strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none',
        } : {}),
        ...(font.underline?.startsWith('double') ? { doubleUnderline: true } : {}),
        ...(font.verticalAlignment ? { verticalAlign: font.verticalAlignment } : {}),
    };
}

export function previewCellStyle(style:TextStyle, numberFormatEvaluation?:{color?:string;kind?:string}) {
    const fill = style.fill.kind === 'pattern' && style.fill.pattern === 'solid'
        ? style.fill.foreground?.rgb : undefined;
    const gradient = style.fill.kind === 'gradient' && (style.fill.stops?.length??0) > 0
        ? previewGradient(style.fill) : undefined;
    const pattern = style.fill.kind === 'pattern' ? previewPattern(style.fill) : undefined;
    const rightToLeft = style.alignment.readingOrder === 2;
    const leading = style.border.start ?? style.border.left;
    const trailing = style.border.end ?? style.border.right;
    const leftEdge = rightToLeft ? trailing : leading;
    const rightEdge = rightToLeft ? leading : trailing;
    const diagonal = style.border.diagonal;
    const fontColor = numberFormatColor(numberFormatEvaluation?.color) ?? style.font.color?.rgb;
    return omitUndefined({
        ...previewTextFont(style.font),
        fontSize: style.font.size ?? 11,
        fontWeight: style.font.bold ? 700 : 400,
        fontStyle: style.font.italic ? 'italic' : 'normal',
        ...(fontColor ? { color: cssColor(fontColor) } : {}),
        fontColorSource: style.font.color,
        ...(fill ? { fillColorSource: style.fill.foreground } : {}),
        ...(pattern ? { fillPattern:style.fill.pattern, patternColor:cssColor(style.fill.foreground?.rgb ?? 'FF000000') } : {}),
        ...(fill ? { backgroundColor: cssColor(fill) } : pattern ?? {}),
        ...(gradient ? { backgroundImage: gradient } : {}),
        namedStyle: style.namedStyle?.name,
        locked: style.protection.locked !== false,
        formulaHidden: style.protection.hidden === true,
        fontVerticalAlign: style.font.verticalAlignment,
        underlineStyle: style.font.underline,
        horizontalMode: style.alignment.horizontal,
        ...(style.alignment.horizontal ? { textAlign: alignmentToCss(style.alignment.horizontal) } : {}),
        ...(style.alignment.vertical ? { verticalAlign: style.alignment.vertical === 'center' ? 'middle' : style.alignment.vertical } : {}),
        whiteSpace: style.alignment.wrapText ? 'pre-wrap' : 'nowrap',
        numberFormat: style.numberFormat.code,
        textRotation: style.alignment.textRotation ?? 0,
        indent: (style.alignment.indent ?? 0) + (style.alignment.relativeIndent ?? 0),
        shrinkToFit: style.alignment.shrinkToFit === true,
        readingOrder: style.alignment.readingOrder ?? 0,
        ...(leftEdge?.style ? { borderLeft: previewBorder(leftEdge) } : {}),
        ...(rightEdge?.style ? { borderRight: previewBorder(rightEdge) } : {}),
        ...(style.border.top?.style ? { borderTop: previewBorder(style.border.top) } : {}),
        ...(style.border.bottom?.style ? { borderBottom: previewBorder(style.border.bottom) } : {}),
        ...(diagonal?.style && diagonal.style !== 'none' && (style.border.diagonalUp || style.border.diagonalDown) ? {
            diagonalBorder: { up: style.border.diagonalUp, down: style.border.diagonalDown,
                color: cssColor(diagonal.color?.rgb ?? 'FF000000'), style: diagonal.style, width: borderWidth(diagonal.style) },
        } : {}),
    });
}
function previewPattern(fill:Fill) {
    if (!fill.pattern || fill.pattern === 'none' || fill.pattern === 'solid') return undefined;
    const ink = cssColor(fill.foreground?.rgb ?? 'FF000000');
    const backgroundColor = cssColor(fill.background?.rgb ?? 'FFFFFFFF');
    const patterns:Record<string,[number,string]> = {
        mediumGray: [2, 'M0 0h1v1H0zM1 1h1v1H1z'], darkGray: [2, 'M0 0h2v1H1v1H0z'],
        lightGray: [2, 'M0 0h1v1H0z'], gray125: [4, 'M0 0h1v1H0zM2 2h1v1H2z'], gray0625: [4, 'M0 0h1v1H0z'],
    };
    const stipple = patterns[fill.pattern];
    if (stipple) {
        const [size, path] = stipple;
        const tile = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}"><path fill="${ink}" d="${path}"/></svg>`;
        return { backgroundColor, backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(tile)}")` };
    }
    const orientation = fill.pattern.replace(/^(dark|light)/u, '');
    const orientations:Record<string,number[]> = { Horizontal: [0], Vertical: [90], Down: [45], Up: [-45], Grid: [0, 90], Trellis: [45, -45] };
    const angles = orientations[orientation];
    if (!angles) return undefined;
    const width = fill.pattern.startsWith('dark') ? 2 : 1;
    return { backgroundColor, backgroundImage: angles.map((angle: number) =>
        `repeating-linear-gradient(${angle}deg, ${ink} 0 ${width}px, transparent ${width}px 5px)`).join(', ') };
}
// Color1 through Color56 use the legacy indexed palette at offsets 8 through 63.
function numberFormatColor(color: string|undefined) {
    if (!color) return;
    const name = color.toLowerCase();
    const rgb = name.startsWith('color') ? XLSX_INDEXED_COLORS[Number(name.slice(5)) + 7]?.slice(-6) : NUMBER_FORMAT_COLORS[name];
    return rgb ? `FF${rgb}` : undefined;
}
export function previewNumberFormatColor(color: string|undefined, fontColor?:string) {
    const rgb = numberFormatColor(color) ?? fontColor;
    return rgb ? cssColor(rgb) : undefined;
}
function previewGradient(fill:Fill) {
    const stops = (fill.stops??[]).map(({ position, color }) => `${cssColor(color.rgb??'')} ${Math.round(position * 10000) / 100}%`).join(', ');
    if (fill.type === 'path')
        return `radial-gradient(ellipse at center, ${stops})`;
    const cssDegrees = ((90 - (fill.degree ?? 0)) % 360 + 360) % 360;
    return `linear-gradient(${cssDegrees}deg, ${stops})`;
}
function borderWidth(style: string) {
    return ['medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot'].includes(style) ? 2
        : ['thick', 'double'].includes(style) ? 3 : 1;
}
function previewBorder(border:NonNullable<Border['left']>) {
    const width = !border.style || border.style === 'none' ? 0 : borderWidth(border.style);
    const kind = border.style === 'dashed' || border.style?.includes('Dash') ? 'dashed'
        : border.style === 'dotted' || border.style === 'hair' ? 'dotted'
            : border.style === 'double' ? 'double' : 'solid';
    return `${width}px ${kind} ${cssColor(border.color?.rgb ?? 'FF000000')}`;
}
function cssColor(argb: string) {
    const alpha = Number.parseInt(argb.slice(0, 2), 16);
    if (alpha === 255)
        return `#${argb.slice(-6)}`;
    const red = Number.parseInt(argb.slice(2, 4), 16);
    const green = Number.parseInt(argb.slice(4, 6), 16);
    const blue = Number.parseInt(argb.slice(6, 8), 16);
    return `rgba(${red}, ${green}, ${blue}, ${Math.round(alpha / 255 * 1000) / 1000})`;
}

const NUMBER_FORMAT_COLORS:Readonly<Record<string,string>> = Object.freeze({
    black: '000000', blue: '0000FF', cyan: '00FFFF', green: '008000',
    magenta: 'FF00FF', red: 'FF0000', white: 'FFFFFF', yellow: 'FFFF00',
});
function alignmentToCss(value: string) {
    if (value === 'centerContinuous')
        return 'center';
    if (value === 'distributed' || value === 'justify' || value === 'fill')
        return 'justify';
    return value;
}
export function previewDataType(richValue: XlsxRichValueModel, showDataTypeIcons: boolean) {
    const cardFields = richValue.entries.flatMap((entry) => entry.visibility.showInCardView && isPreviewScalar(entry.value)
        ? [{ key: entry.key, valueType: entry.valueType, value: entry.value }]
        : []);
    return {
        type: richValue.type,
        ...(richValue.displayText !== undefined ? { displayText: richValue.displayText } : {}),
        ...optionalField('fallbackText', fallbackText(richValue)),
        ...(richValue.icon ? {
            icon: { kind: richValue.icon.kind, value: richValue.icon.value, visible: showDataTypeIcons },
        } : {}),
        cardFields,
        dotNotationKeys: richValue.entries.filter(({ visibility }) => visibility.showInDotNotation).map(({ key }) => key),
        autoCompleteKeys: richValue.entries.filter(({ visibility }) => visibility.showInAutoComplete).map(({ key }) => key),
    };
}
export function fallbackText(richValue: XlsxRichValueModel) {
    const value = richValue.fallback?.value;
    if (value === undefined)
        return undefined;
    return typeof value === 'object' ? value.code : String(value);
}
function isPreviewScalar(value:unknown):value is string|number|boolean {
    return typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean';
}
export function parseSpreadsheetMerge(ref: string) {
    const range = parseSpreadsheetRange(ref);
    return range ? { ref, ...range } : null;
}
export function parseSpreadsheetRange(ref: string) {
    const [startRef, endRef = startRef] = ref.split(':');
    const start = parseSpreadsheetCellReference(startRef ?? '');
    const end = parseSpreadsheetCellReference(endRef ?? '');
    return start && end
        ? {
            startRow: start.row,
            startColumn: start.column,
            endRow: end.row,
            endColumn: end.column,
        }
        : null;
}
export function parseSpreadsheetCellReference(ref: string) {
    const match = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
    if (!match) {
        return null;
    }
    return {
        column: spreadsheetColumnNameToNumber(match[1] ?? ''),
        row: Number.parseInt(match[2] ?? '0', 10),
    };
}
function spreadsheetColumnNameToNumber(name: string) {
    let value = 0;
    for (const char of name.toUpperCase()) {
        value = value * 26 + char.charCodeAt(0) - 64;
    }
    return value;
}

export function projectWorksheetHyperlinks(semanticHyperlinks: readonly XlsxWorksheetHyperlinkModel[]) {
    return semanticHyperlinks.flatMap((hyperlink) => {
        const range = parseSpreadsheetRange(hyperlink.reference);
        const localPath = hyperlink.kind==='external' && hyperlink.activation==='confirmation-required'
            ? localHyperlink(hyperlink.target) : undefined;
        return range ? [{
                ref: hyperlink.reference,
                ...range,
                kind: hyperlink.kind,
                ...(hyperlink.target !== undefined ? { target: hyperlink.target } : {}),
                ...(hyperlink.location !== undefined ? { location: hyperlink.location } : {}),
                ...(hyperlink.tooltip !== undefined ? { tooltip: hyperlink.tooltip } : {}),
                ...(hyperlink.display !== undefined ? { display: hyperlink.display } : {}),
                activation: hyperlink.activation,
                ...(localPath ? { localPath } : {}),
            }] : [];
    });
}
