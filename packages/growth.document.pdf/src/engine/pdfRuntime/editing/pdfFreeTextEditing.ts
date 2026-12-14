// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfFreeTextEditing.mjs
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfHelveticaWinAnsiWidths } from '../font/pdfFontMetrics.js';
import { pdfPredefinedEncodingNames } from '../font/pdfStandardEncodingTables.js';
const helvetica=pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding);
export function validatePdfFreeTextCommand(command, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'];
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF FreeText geometry requires finite x, y, width, and height');
        }
        if (command.width <= 0 || command.height <= 0) {
            throw new RangeError('PDF FreeText size must be positive');
        }
    }
    if (!update || command.text !== undefined) validateFreeText(command.text);
    if (command.fontSize !== undefined && (!Number.isFinite(command.fontSize) || command.fontSize <= 0)) {
        throw new RangeError('PDF FreeText fontSize must be positive');
    }
    for (const key of ['color','textColor','borderColor','fillColor']) {
        if (command[key] !== undefined) validateRgb(command[key],key);
    }
    if (command.borderWidth!==undefined && (!Number.isFinite(command.borderWidth) || command.borderWidth<0 || command.borderWidth>14400)) {
        throw new RangeError('PDF FreeText border width must be a nonnegative page length');
    }
    if (command.borderStyle!==undefined && !['S','D'].includes(command.borderStyle)) {
        throw new RangeError('PDF FreeText border style must be solid or dashed');
    }
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF FreeText opacity must be a number from 0 through 1');
    }
    if (update && !hasGeometry && ['text','fontSize','color','textColor','borderColor','fillColor','borderWidth','borderStyle','opacity']
        .every(key=>command[key]===undefined)) {
        throw new TypeError('PDF FreeText update requires a geometry, content, or appearance change');
    }
}

export function pdfFreeTextRect(command, fallback) {
    if (command.x !== undefined) return [command.x, command.y, command.x + command.width, command.y + command.height];
    if (!Array.isArray(fallback) || fallback.length !== 4) throw new Error('PDF FreeText annotation has no editable Rect');
    return [...fallback];
}

export function pdfFreeTextStyle(command, entries = {}) {
    const rect = pdfFreeTextRect(command, entries.Rect);
    const border=entries.BS?.entries ?? {};
    const color=command.textColor ?? command.color ?? parseDefaultAppearanceColor(entries.DA) ?? rgb(entries.C,[0,0,0]);
    const borderWidth=command.borderWidth ?? (typeof border.W==='number' && border.W>=0 ? border.W : 1);
    const borderStyle=command.borderStyle ?? (border.S?.value==='D' ? 'D' : 'S');
    const dash=Array.isArray(border.D) && border.D.length && border.D.every(value=>typeof value==='number' && value>=0)
        && border.D.some(value=>value>0) ? [...border.D] : [3,2];
    return Object.freeze({
        rect,
        text: command.text ?? (typeof entries.Contents === 'string' ? entries.Contents : ''),
        fontSize: command.fontSize ?? parseDefaultAppearanceFontSize(entries.DA) ?? 12,
        color,
        borderColor: command.borderColor ?? command.color ?? rgb(entries.C,color),
        borderWidth,borderStyle,dash,
        fillColor: command.fillColor ?? rgb(entries.IC, [1, 1, 1]),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 1),
    });
}

export function pdfFreeTextDefaultAppearance(style) {
    return `/Helv ${formatNumber(style.fontSize)} Tf ${style.color.map(formatNumber).join(' ')} rg`;
}
export function pdfFreeTextEntries(style) {
    return {Rect:style.rect,Contents:style.text,DA:pdfFreeTextDefaultAppearance(style),C:[...style.borderColor],
        IC:[...style.fillColor],CA:style.opacity,BS:dict({Type:name('Border'),W:style.borderWidth,S:name(style.borderStyle),
            ...(style.borderStyle==='D' ? {D:[...style.dash]} : {})})};
}

export function createPdfFreeTextAppearanceStream(style) {
    const { program, entries } = pdfFreeTextAppearanceProgram(style);
    return pdfAuthoredContentDraft(program, entries);
}

// The screen fallback and an explicitly authored appearance use the same layout.
// Merely viewing a missing AP must never add an indirect stream to the document.
export function pdfFreeTextAppearanceProgram(style) {
    const width = style.rect[2] - style.rect[0];
    const height = style.rect[3] - style.rect[1];
    const commands = [
        'q', '/GS0 gs', `${style.fillColor.map(formatNumber).join(' ')} rg`,
        `0 0 ${formatNumber(width)} ${formatNumber(height)} re`, 'f',
    ];
    const borderWidth=Math.min(style.borderWidth,width,height);
    if (borderWidth>0) {
        const inset=formatNumber(borderWidth/2);
        commands.push(`${style.borderColor.map(formatNumber).join(' ')} RG`,`${formatNumber(borderWidth)} w`);
        if (style.borderStyle==='D') commands.push(`[${style.dash.map(formatNumber).join(' ')}] 0 d`);
        commands.push(`${inset} ${inset} ${formatNumber(width-borderWidth)} ${formatNumber(height-borderWidth)} re`,'S');
    }
    commands.push('BT',`/Helv ${formatNumber(style.fontSize)} Tf`,`${style.color.map(formatNumber).join(' ')} rg`);
    const lineHeight = style.fontSize * 1.2;
    const startY = Math.max(style.fontSize * 0.25, height - style.fontSize * 1.15);
    const lines = wrapAppearanceText(style.text,Math.max(1,width-8)*1000/style.fontSize,1+Math.floor(startY/lineHeight));
    for (const [index, line] of lines.entries()) {
        commands.push(`1 0 0 1 4 ${formatNumber(startY - index * lineHeight)} Tm`, `(${escapeLiteralString(line)}) Tj`);
    }
    commands.push('ET', 'Q');
    return { program: commands.join('\n'), entries: {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1,
        BBox: [0, 0, width, height],
        Resources: dict({
            Font: dict({ Helv: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding') }) }),
            ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), ca: style.opacity, CA: style.opacity }) }),
        }),
    } };
}

function wrapAppearanceText(source, max, rows) {
    const lines=[];
    for (const paragraph of source.replaceAll('\t','    ').split(/\r\n?|\n/u)) {
        if (!paragraph) lines.push('');
        let start=0;
        while (start<paragraph.length && lines.length<rows) {
            let end=start;
            let width=0;
            let space=-1;
            while (end<paragraph.length) {
                const char=paragraph[end];
                width+=helvetica[char.charCodeAt(0)-32] ?? 556;
                if (end>start && width>max) break;
                if (char===' ') space=end;
                end++;
            }
            if (end<paragraph.length && space>start) end=space;
            lines.push(paragraph.slice(start,end));
            start=end;
            while (paragraph[start]===' ') start++;
        }
        if (lines.length>=rows) break;
    }
    return lines;
}

function validateFreeText(value) {
    if (typeof value !== 'string' || value.length === 0) throw new TypeError('PDF FreeText text must not be empty');
    if (!/^[\u0000-\u00ff]*$/u.test(value)) throw new Error('PDF FreeText outside Latin-1 requires an explicit embedded font');
}

function validateRgb(value, nameValue) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError(`PDF FreeText ${nameValue} must contain three numbers from 0 through 1`);
    }
}

function parseDefaultAppearanceFontSize(value) {
    if (typeof value !== 'string') return undefined;
    const match = /(?:^|\s)(?:\/[A-Za-z0-9#]+\s+)?([+-]?(?:\d+\.?\d*|\.\d+))\s+Tf(?:\s|$)/u.exec(value);
    const result = Number(match?.[1]);
    return Number.isFinite(result) && result > 0 ? result : undefined;
}

function parseDefaultAppearanceColor(value) {
    if (typeof value!=='string') return;
    const number='([+-]?(?:\\d+\\.?\\d*|\\.\\d+))';
    const color=new RegExp(`(?:^|\\s)${number}(?:\\s+${number}\\s+${number})?\\s+(rg|g)(?=\\s|$)`,'gu');
    const last=Array.from(value.matchAll(color)).at(-1);
    if (!last || (last[4]==='rg')!==(last[2]!==undefined)) return;
    const channels=last[4]==='rg' ? last.slice(1,4).map(Number) : Array(3).fill(Number(last[1]));
    if (channels.every(channel=>Number.isFinite(channel) && channel>=0 && channel<=1)) return channels;
}

function rgb(value, fallback) {
    return Array.isArray(value) && value.length === 3 && value.every(Number.isFinite) ? [...value] : [...fallback];
}

function escapeLiteralString(value) {
    return value.replaceAll('\\', '\\\\').replaceAll('(', '\\(').replaceAll(')', '\\)');
}

function name(value) { return { kind: 'name', value }; }
function dict(entries) { return { kind: 'dict', entries }; }
function formatNumber(value) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
