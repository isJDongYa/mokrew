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
export function previewConditionalVisual(visual: Record<string, any>) {
    return {
        ...visual,
        thresholds: visual.thresholds.map((threshold: any) => ({ ...threshold })),
        ...(visual.colors ? { colors: visual.colors.map((color: any) => ({ ...color })) } : {}),
        ...(visual.color ? { color: { ...visual.color } } : {}),
    };
}
export function conditionalCalendar(dateSystem: '1900' | '1904' | 'strict1900', date = new Date()) {
    const todaySerial=xlsxDateTimeToSerial({year:date.getFullYear(),month:date.getMonth()+1,day:date.getDate(),
        hour:0,minute:0,second:0,nanosecond:0},dateSystem);
    return {todaySerial,dateSystem};
}
export function applyConditionalFormattingToCells(rows: any[], rules: OfficeSpreadsheetConditionalFormattingRule[], formula?: (...args: any[]) => any, valueList?: (...args: any[]) => any, cellValue = conditionalCellValue, dateSystem='1900') {
    if (!rules.length) return;
    const cells = rows.flatMap(({ cells: rowCells }) => rowCells);
    const calendar=rules.some(rule=>rule.type==='timePeriod')?conditionalCalendar(dateSystem as Parameters<typeof conditionalCalendar>[0]):undefined;
    const stopped = new Set();
    const presentations = new Map();
    for (const rule of rules) {
        if (!rule.type) continue;
        const ranges = rule.ranges.map(parseSpreadsheetRange).filter(Boolean);
        const covered = cells.filter(cell => ranges.some(range => cell.row >= range!.startRow && cell.row <= range!.endRow
            && cell.column >= range!.startColumn && cell.column <= range!.endColumn));
        const values = valueList && ((rule as OfficeSpreadsheetConditionalFormattingRule & Record<string, any>).visual || ['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type))
            ? valueList(rule) : covered.map(cellValue);
        const visualValues = (rule as OfficeSpreadsheetConditionalFormattingRule & Record<string, any>).visual ? orderedVisualValues(values) : undefined;
        for (const cell of covered) {
            const value = cellValue(cell);
            const evaluateFormula = formula ? (expression: string) => formula(rule, cell, expression) : undefined;
            const visual = (rule as OfficeSpreadsheetConditionalFormattingRule & Record<string, any>).visual ? conditionalVisualPresentation((rule as OfficeSpreadsheetConditionalFormattingRule & Record<string, any>).visual, value, visualValues, evaluateFormula) : undefined;
            const matches = visual !== undefined || evaluateXlsxConditionalFormatting(rule, value, { ...calendar, values, evaluateFormula });
            if (!matches) continue;
            const presentation = presentations.get(cell.ref) ?? { ruleIds: [], matchedRuleIds: [], style: {}, visuals: [] };
            presentation.matchedRuleIds.push(rule.id);
            presentations.set(cell.ref, presentation);
            if (stopped.has(cell.ref)) continue;
            presentation.ruleIds.push(rule.id);
            const incoming = (rule as OfficeSpreadsheetConditionalFormattingRule & Record<string, any>).differentialStyle ? previewDifferentialStyle((rule as OfficeSpreadsheetConditionalFormattingRule & Record<string, any>).differentialStyle) : {};
            if (visual?.kind === 'colorScale') incoming.backgroundColor = visual.color;
            for (const [property, value] of Object.entries(incoming)) {
                if (!Object.hasOwn(presentation.style, property)) presentation.style[property] = value;
            }
            if (visual && !presentation.visuals.some((item: Record<string, any>) => item.kind === visual.kind)) presentation.visuals.push(visual);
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
function conditionalCellValue(cell: Record<string, any>) {
    const value = cell.rawValue ?? cell.value;
    if (typeof value === 'number') return value;
    if ((cell.textKind === 'number' || cell.textKind === 'date') && typeof value === 'string' && value.trim() && Number.isFinite(Number(value))) {
        return Number(value);
    }
    return value;
}
export function orderedVisualValues(values: number[]) {
    return values.filter(Number.isFinite).sort((left, right) => left - right);
}

export function conditionalVisualPresentation(visual: Record<string, any>, candidate: number, sorted: any, evaluateFormula: ((expression: any) => any) | undefined) {
    if (!Number.isFinite(candidate) || !sorted.length)
        return undefined;
    const minimum = sorted[0];
    const maximum = sorted.at(-1);
    if (visual.kind === 'colorScale') {
        const thresholds = visual.thresholds.map((threshold: any) => conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula));
        const colors = visual.colors.map(conditionalColor);
        if (thresholds.some((threshold: any) => threshold === undefined) || colors.some((color: any) => !color))
            return undefined;
        const color = interpolatedConditionalColor(candidate, thresholds, colors);
        return color ? { kind: 'colorScale', color } : undefined;
    }
    if (visual.kind === 'dataBar') {
        const low = conditionalThreshold(visual.thresholds[0], sorted, minimum, maximum, evaluateFormula);
        const high = conditionalThreshold(visual.thresholds[1], sorted, minimum, maximum, evaluateFormula);
        if (low === undefined || high === undefined)
            return undefined;
        const ratio = high === low ? 1 : clamp((candidate - low) / (high - low), 0, 1);
        const minLength = visual.minLength ?? 10;
        const maxLength = visual.maxLength ?? 90;
        return {
            kind: 'dataBar', ...(visual.gradient===false&&{gradient:false}), percentage: round(minLength + ratio * (maxLength - minLength)),
            color: conditionalColor(visual.color) ?? '#4472C4', showValue: visual.showValue !== false,
        };
    }
    const thresholds = visual.thresholds.map((threshold: any) => conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula));
    if (thresholds.some((threshold: any) => threshold === undefined))
        return undefined;
    let iconIndex = 0;
    for (let index = 0; index < thresholds.length; index += 1) {
        const inclusive = visual.thresholds[index].greaterThanOrEqual !== false;
        if (inclusive ? candidate >= thresholds[index] : candidate > thresholds[index])
            iconIndex = index;
    }
    if (visual.reverse)
        iconIndex = thresholds.length - iconIndex - 1;
    return {
        kind: 'iconSet', iconSet: visual.iconSet, iconIndex, iconCount: thresholds.length,
        showValue: visual.showValue !== false,
    };
}
function conditionalThreshold(threshold: Record<string, any>, sorted: number[], minimum: number, maximum: number, evaluateFormula: ((expression: any) => any) | undefined) {
    if (threshold.type === 'min')
        return minimum;
    if (threshold.type === 'max')
        return maximum;
    const value = threshold.type === 'formula' ? Number(evaluateFormula?.(threshold.value) ?? threshold.value) : Number(threshold.value);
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
        return sorted[lower]! + (sorted[upper]! - sorted[lower]!) * (rank - lower);
    }
    return undefined;
}
function conditionalColor(color: Record<string, any>) {
    const rgb = color?.resolvedRgb ?? color?.rgb;
    if (rgb && /^[0-9A-F]{8}$/iu.test(rgb))
        return cssColor(rgb.toUpperCase());
    return undefined;
}
function interpolatedConditionalColor(value: number, thresholds: any[], colors: any[]) {
    if (value <= thresholds[0])
        return colors[0];
    if (value >= thresholds.at(-1))
        return colors.at(-1);
    for (let index = 1; index < thresholds.length; index += 1) {
        if (value <= thresholds[index]) {
            const span = thresholds[index] - thresholds[index - 1];
            const ratio = span === 0 ? 1 : (value - thresholds[index - 1]) / span;
            return mixCssColors(colors[index - 1], colors[index], ratio);
        }
    }
    return colors.at(-1);
}
function mixCssColors(left: string, right: string, ratio: number) {
    const first = cssColorComponents(left);
    const second = cssColorComponents(right);
    if (!first || !second)
        return ratio < 0.5 ? left : right;
    const alpha = first[3]! + (second[3]! - first[3]!) * ratio;
    const channels = [0, 1, 2].map((index) => Math.round(first[index]! + (second[index]! - first[index]!) * ratio));
    if (Math.abs(alpha - 1) < 0.0005)
        return `#${channels.map((channel) => channel.toString(16).padStart(2, '0')).join('').toUpperCase()}`;
    return `rgba(${channels.join(', ')}, ${round(alpha, 3)})`;
}
function cssColorComponents(value: string) {
    const hex = /^#([0-9A-F]{6})$/iu.exec(value);
    if (hex)
        return [0, 2, 4].map((offset) => Number.parseInt(hex[1]!.slice(offset, offset + 2), 16)).concat(1);
    const rgba = /^rgba\((\d+), (\d+), (\d+), ([\d.]+)\)$/u.exec(value);
    return rgba ? [Number(rgba[1]), Number(rgba[2]), Number(rgba[3]), Number(rgba[4])] : undefined;
}
export function previewDifferentialStyle(style: Record<string, any>) {
    const output: Record<string, any> = {};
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
        if (['solid', 'none'].includes(style.fill.pattern) && fill?.rgb) {
            output.backgroundColor = cssColor(fill.rgb);
            output.backgroundImage = 'none';
        } else Object.assign(output, previewPattern(style.fill));
    }
    if (style.fill?.kind === 'gradient' && style.fill.stops.length) output.backgroundImage = previewGradient(style.fill);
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
export function previewTextDetails(cell: XlsxWorksheetCellModel | undefined, sharedStrings: Record<string, any>, phoneticProperties: XlsxPhoneticProperties | undefined, { styles, theme }: Record<string, any> = { styles: defaultXlsxStylesModel() }) {
    const content = cell?.content;
    if (!content || (content.kind as string | undefined) === 'blank') return { occupied: !!cell?.formula };
    const isText = ['inlineString', 'sharedString', 'formulaString'].includes(content.kind);
    const rich = content.kind === 'inlineString' ? content.value
        : content.kind === 'sharedString' ? sharedStrings[content.index] : undefined;
    // A rich value can have a valid display string and an OOXML #VALUE!
    // fallback for readers that do not understand its type.
    const data = cell.metadata?.richValue;
    const displaysText = content.kind === 'error' && content.code === '#VALUE!' && data && data.type !== '_error' &&
        (data.displayText !== undefined || typeof data.fallback?.value === 'string');
    const result: Record<string, any> = { occupied: true, textKind: isText || displaysText ? 'text' : content.kind };
    if (!rich) return result;
    const phonetic = rich.phoneticProperties ?? phoneticProperties;
    const font = phonetic && styles.fonts[phonetic.fontId];
    const readingStyle = font ? previewTextFont(resolveFont(font, theme, styles.colors)) : { fontSize: 6 };
    const pronunciations = cell.phonetic ? rich.phoneticRuns?.map(({ start, end, text }: Record<string, any>) => ({
        start, end, text, style: readingStyle, alignment: phonetic?.alignment, type: phonetic?.type,
    })) : undefined;
    if (rich.kind === 'rich' || pronunciations?.length) {
        const runs = rich.kind === 'rich' ? rich.runs.map(({ text, properties }: Record<string, any>) => ({
            text, ...(properties ? { style: previewTextFont(resolveDifferentialFont({
                ...properties, name: properties.font, size: properties.fontSize,
                color: properties.color?.kind === 'rgb' ? { ...properties.color, rgb: properties.color.argb } : properties.color,
            }, theme, styles.colors)) } : {}),
        })) : [{ text: rich.text }];
        result.richText = { runs, ...(pronunciations?.length ? { pronunciations } : {}) };
    }
    return result;
}

function previewTextFont(font: Record<string, any>) {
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

export function previewCellStyle(style: Record<string, any>, numberFormatEvaluation?: Record<string, any>) {
    const fill = style.fill.kind === 'pattern' && style.fill.pattern === 'solid'
        ? style.fill.foreground?.rgb : undefined;
    const gradient = style.fill.kind === 'gradient' && style.fill.stops.length > 0
        ? previewGradient(style.fill) : undefined;
    const pattern = style.fill.kind === 'pattern' ? previewPattern(style.fill) : undefined;
    const rightToLeft = style.alignment.readingOrder === 2;
    const leading = style.border.start ?? style.border.left;
    const trailing = style.border.end ?? style.border.right;
    const leftEdge = rightToLeft ? trailing : leading;
    const rightEdge = rightToLeft ? leading : trailing;
    const diagonal = style.border.diagonal;
    const fontColor = numberFormatColor(numberFormatEvaluation?.color) ?? style.font.color?.rgb;
    return {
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
    };
}
function previewPattern(fill: Record<string, any>) {
    if (fill.pattern === 'none' || fill.pattern === 'solid') return undefined;
    const ink = cssColor(fill.foreground?.rgb ?? 'FF000000');
    const backgroundColor = cssColor(fill.background?.rgb ?? 'FFFFFFFF');
    const stipple = ({
        mediumGray: [2, 'M0 0h1v1H0zM1 1h1v1H1z'], darkGray: [2, 'M0 0h2v1H1v1H0z'],
        lightGray: [2, 'M0 0h1v1H0z'], gray125: [4, 'M0 0h1v1H0zM2 2h1v1H2z'], gray0625: [4, 'M0 0h1v1H0z'],
    } as Record<string, any>)[fill.pattern];
    if (stipple) {
        const [size, path] = stipple;
        const tile = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}"><path fill="${ink}" d="${path}"/></svg>`;
        return { backgroundColor, backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(tile)}")` };
    }
    const orientation = fill.pattern.replace(/^(dark|light)/u, '');
    const angles = ({ Horizontal: [0], Vertical: [90], Down: [45], Up: [-45], Grid: [0, 90], Trellis: [45, -45] } as Record<string, any>)[orientation];
    if (!angles) return undefined;
    const width = fill.pattern.startsWith('dark') ? 2 : 1;
    return { backgroundColor, backgroundImage: angles.map((angle: number) =>
        `repeating-linear-gradient(${angle}deg, ${ink} 0 ${width}px, transparent ${width}px 5px)`).join(', ') };
}
// Color1 through Color56 use the legacy indexed palette at offsets 8 through 63.
function numberFormatColor(color: string) {
    if (!color) return;
    const name = color.toLowerCase();
    const rgb = name.startsWith('color') ? XLSX_INDEXED_COLORS[Number(name.slice(5)) + 7]?.slice(-6) : NUMBER_FORMAT_COLORS[name as keyof typeof NUMBER_FORMAT_COLORS];
    return rgb ? `FF${rgb}` : undefined;
}
export function previewNumberFormatColor(color: any) {
    const rgb = numberFormatColor(color);
    return rgb ? cssColor(rgb) : undefined;
}
function previewGradient(fill: Record<string, any>) {
    const stops = fill.stops.map(({ position, color }: Record<string, any>) => `${cssColor(color.rgb)} ${Math.round(position * 10000) / 100}%`).join(', ');
    if (fill.type === 'path')
        return `radial-gradient(ellipse at center, ${stops})`;
    const cssDegrees = ((90 - (fill.degree ?? 0)) % 360 + 360) % 360;
    return `linear-gradient(${cssDegrees}deg, ${stops})`;
}
function borderWidth(style: string) {
    return ['medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot'].includes(style) ? 2
        : ['thick', 'double'].includes(style) ? 3 : 1;
}
function previewBorder(border: Record<string, any>) {
    const width = border.style === 'none' ? 0 : borderWidth(border.style);
    const kind = border.style === 'dashed' || border.style.includes('Dash') ? 'dashed'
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

const NUMBER_FORMAT_COLORS = Object.freeze({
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
    const cardFields = richValue.entries.flatMap((entry) => entry.visibility.showInCardView && isPreviewScalar(entry.value as string | number | boolean)
        ? [{ key: entry.key, valueType: entry.valueType, value: entry.value }]
        : []);
    return {
        type: richValue.type,
        ...(richValue.displayText !== undefined ? { displayText: richValue.displayText } : {}),
        ...(fallbackText(richValue) !== undefined ? { fallbackText: fallbackText(richValue) } : {}),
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
function isPreviewScalar(value: string | number | boolean) {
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

export function projectWorksheetHyperlinks(semanticHyperlinks: readonly any[]) {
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
