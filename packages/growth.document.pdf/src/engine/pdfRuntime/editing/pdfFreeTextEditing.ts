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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { type FreeText, type Rectangle, finiteArray, isRectangle, rgb } from './pdfAnnotationCommands.js';
import { isPdfName, isPdfDict, type PdfDictValue, type PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfHelveticaWinAnsiWidths } from '../font/pdfFontMetrics.js';
import { pdfPredefinedEncodingNames } from '../font/pdfStandardEncodingTables.js';
const helvetica=pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding);
export function validatePdfFreeTextCommand(command: FreeText, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'] as const;
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF FreeText geometry requires finite x, y, width, and height');
        }
        if ((command.width ?? 0) <= 0 || (command.height ?? 0) <= 0) {
            throw new RangeError('PDF FreeText size must be positive');
        }
    }
    if (!update || command.text !== undefined) validateFreeText(command.text);
    if (command.calloutElbow!==undefined && (!isList(command.calloutElbow) || command.calloutElbow.length!==2 ||
        !command.calloutElbow.every(Number.isFinite))) throw new TypeError('引线折点必须是有效的页面坐标。');
    if (command.calloutTarget !== undefined) {
        if (!isList(command.calloutTarget) || command.calloutTarget.length !== 2 || !command.calloutTarget.every(Number.isFinite)) {
            throw new TypeError('引线目标必须是有效的页面坐标。');
        }
        if (hasGeometry) calloutGeometry(pdfFreeTextRect(command), command.calloutTarget,command.calloutElbow);
    }
    if (command.fontSize !== undefined && (!Number.isFinite(command.fontSize) || command.fontSize <= 0)) {
        throw new RangeError('PDF FreeText fontSize must be positive');
    }
    for (const key of ['color','textColor','borderColor','fillColor'] as const) {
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
    if (update && command.calloutTarget === undefined && command.calloutElbow===undefined && !hasGeometry && (['text','fontSize','color','textColor','borderColor','fillColor','borderWidth','borderStyle','opacity'] as const)
        .every(key=>command[key]===undefined)) {
        throw new TypeError('PDF FreeText update requires a geometry, content, or appearance change');
    }
}

export function pdfFreeTextRect(command: FreeText, fallback?: PdfValue): Rectangle {
    if (command.x !== undefined) return [command.x, command.y, command.x + command.width, command.y + command.height];
    if (!isRectangle(fallback)) throw new Error('PDF FreeText annotation has no editable Rect');
    return [...fallback];
}

function calloutGeometry(box: Rectangle, target: number[], elbow?: number[]) {
    const [left,bottom,right,top] = box;
    const [x,y] = target;
    if (x===undefined || y===undefined) throw new TypeError('引线目标必须是有效的页面坐标。');
    if (x>=left && x<=right && y>=bottom && y<=top) throw new RangeError('请将说明框移到引线目标外。');
    const side=x<left || x>right;
    const px=side ? (x<left ? left : right) : (left+right)/2;
    const py=side ? (bottom+top)/2 : (y<bottom ? bottom : top);
    const offset=(amount: number)=>Math.sign(amount)*Math.min(14, Math.abs(amount)*.45);
    const [elbowX,elbowY]=elbow ?? [px+(side ? offset(x-px) : 0),py+(side ? 0 : offset(y-py))];
    if (elbowX===undefined || elbowY===undefined) throw new TypeError('引线折点必须是有效的页面坐标。');
    if (elbow && (Math.hypot(elbowX-x,elbowY-y)<.01 || Math.hypot(elbowX-px,elbowY-py)<.01 ||
        (side ? (elbowX-px)*(x-px)<0 : (elbowY-py)*(y-py)<0))) {
        throw new RangeError('请将折点放在引线一侧的说明框外，并避开两个端点。');
    }
    const rect: Rectangle=[Math.min(x-8,left,elbowX-1),Math.min(y-8,bottom,elbowY-1),
        Math.max(x+8,right,elbowX+1),Math.max(y+8,top,elbowY+1)];
    const callout:[number,number,number,number,number,number]=[x,y,elbowX,elbowY,px,py];
    const insets = [Math.abs(left-rect[0]),Math.abs(bottom-rect[1]),Math.abs(right-rect[2]),Math.abs(top-rect[3])];
    return {rect, callout, insets};
}

export function pdfFreeTextStyle(command: FreeText, entries: Partial<Record<string, PdfValue>> = {}) {
    const original=entries.Rect;
    const inset=entries.RD;
    const line=finiteArray(entries.CL) ? entries.CL : undefined;
    const target=command.calloutTarget ?? (isPdfName(entries.IT) && entries.IT.value==='FreeTextCallout' && line && line.length>=4
        ? line.slice(0,2) : undefined);
    const previous = target && isRectangle(inset) && isRectangle(original)
        ? [original[0]+inset[0],original[1]+inset[1],original[2]-inset[2],original[3]-inset[3]] : original;
    const box = pdfFreeTextRect(command, previous);
    if (!target && command.calloutElbow) throw new TypeError('仅有引线的文本框可以调整折点。');
    let elbow=command.calloutElbow;
    if (!elbow && !command.calloutTarget && target && line?.length===6 && isRectangle(previous)) {
        const [, , x,y]=line;
        const automatic=calloutGeometry(previous,target).callout;
        // A dragged elbow is page-relative. A default elbow follows a moved box.
        if (x!==undefined && y!==undefined && Math.hypot(x-automatic[2],y-automatic[3])>.01) elbow=[x,y];
    }
    const geometry=target ? calloutGeometry(box,target,elbow) : {rect:box,callout:undefined,insets:undefined};
    const border=isPdfDict(entries.BS) ? entries.BS.entries : {};
    const color=command.textColor ?? command.color ?? parseDefaultAppearanceColor(entries.DA) ?? rgb(entries.C,[0,0,0]);
    const borderWidth=command.borderWidth ?? (typeof border.W==='number' && border.W>=0 ? border.W : 1);
    const borderStyle=command.borderStyle ?? (isPdfName(border.S) && border.S.value==='D' ? 'D' : 'S');
    const dash=finiteArray(border.D) && border.D.length && border.D.every(value=>value>=0)
        && border.D.some((value: number)=>value>0) ? [...border.D] : [3,2];
    return Object.freeze({
        ...geometry,box,
        text: command.text ?? (typeof entries.Contents === 'string' ? entries.Contents : ''),
        fontSize: command.fontSize ?? parseDefaultAppearanceFontSize(entries.DA) ?? 12,
        color,
        borderColor: command.borderColor ?? command.color ?? rgb(entries.C,color),
        borderWidth,borderStyle,dash,
        fillColor: command.fillColor ?? rgb(entries.IC, [1, 1, 1]),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 1),
    });
}

export function pdfFreeTextDefaultAppearance(style: ReturnType<typeof pdfFreeTextStyle>) {
    return `/Helv ${formatNumber(style.fontSize)} Tf ${style.color.map(formatNumber).join(' ')} rg`;
}
export function pdfFreeTextEntries(style: ReturnType<typeof pdfFreeTextStyle>) {
    return {Rect:style.rect,
        ...(style.callout ? {IT:name('FreeTextCallout'),CL:style.callout,RD:style.insets,LE:name('OpenArrow')} : {}),
        Contents:style.text,DA:pdfFreeTextDefaultAppearance(style),C:[...style.borderColor],
        IC:[...style.fillColor],CA:style.opacity,BS:dict({Type:name('Border'),W:style.borderWidth,S:name(style.borderStyle),
            ...(style.borderStyle==='D' ? {D:[...style.dash]} : {})})};
}

export function createPdfFreeTextAppearanceStream(style: ReturnType<typeof pdfFreeTextStyle>) {
    const { program, entries } = pdfFreeTextAppearanceProgram(style);
    return pdfAuthoredContentDraft(program, entries);
}

// The screen fallback and an explicitly authored appearance use the same layout.
// Merely viewing a missing AP must never add an indirect stream to the document.
export function pdfFreeTextAppearanceProgram(style: ReturnType<typeof pdfFreeTextStyle>) {
    const box=style.box ?? style.rect;
    const width = box[2] - box[0], height = box[3] - box[1];
    const commands = ['q','/GS0 gs'];
    if (style.callout) {
        const [x,y,u,v,a,b]=style.callout;
        const length=Math.hypot(u-x,v-y);
        const dx=(u-x)/length,dy=(v-y)/length,head=Math.min(7,length*.7);
        const xy=(px: number,py: number)=>[px-style.rect[0],py-style.rect[1]].map(formatNumber).join(' ');
        const wing=(side: number)=>xy(x+head*(dx+side*dy*.46),y+head*(dy-side*dx*.46));
        commands.push(style.borderColor.map(formatNumber).join(' ')+' RG',formatNumber(Math.max(1,style.borderWidth))+' w','1 J','1 j',
            xy(a,b)+' m',xy(u,v)+' l',xy(x,y)+' l','S',wing(-1)+' m',xy(x,y)+' l',wing(1)+' l','S',
            '1 0 0 1 '+xy(box[0],box[1])+' cm');
    }
    commands.push(style.fillColor.map(formatNumber).join(' ')+' rg',
        '0 0 '+formatNumber(width)+' '+formatNumber(height)+' re','f');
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
        BBox: [0, 0, style.rect[2]-style.rect[0], style.rect[3]-style.rect[1]],
        Resources: dict({
            Font: dict({ Helv: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding') }) }),
            ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), ca: style.opacity, CA: style.opacity }) }),
        }),
    } };
}

function wrapAppearanceText(source: string, max: number, rows: number) {
    const lines: string[]=[];
    for (const paragraph of source.replaceAll('\t','    ').split(/\r\n?|\n/u)) {
        if (!paragraph) lines.push('');
        let start=0;
        while (start<paragraph.length && lines.length<rows) {
            let end=start;
            let width=0;
            let space=-1;
            while (end<paragraph.length) {
                const char=itemAt(paragraph, end);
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

function validateFreeText(value: string | undefined) {
    if (typeof value !== 'string' || value.length === 0) throw new TypeError('PDF FreeText text must not be empty');
    if (!/^[\u0000-\u00ff]*$/u.test(value)) throw new Error('PDF FreeText outside Latin-1 requires an explicit embedded font');
}

function validateRgb(value: number[], nameValue: string) {
    if (!isList(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError(`PDF FreeText ${nameValue} must contain three numbers from 0 through 1`);
    }
}

function parseDefaultAppearanceFontSize(value: PdfValue | undefined) {
    if (typeof value !== 'string') return undefined;
    const match = /(?:^|\s)(?:\/[A-Za-z0-9#]+\s+)?([+-]?(?:\d+\.?\d*|\.\d+))\s+Tf(?:\s|$)/u.exec(value);
    const result = Number(match?.[1]);
    return Number.isFinite(result) && result > 0 ? result : undefined;
}

function parseDefaultAppearanceColor(value: PdfValue | undefined) {
    if (typeof value!=='string') return;
    const number='([+-]?(?:\\d+\\.?\\d*|\\.\\d+))';
    const color=new RegExp(`(?:^|\\s)${number}(?:\\s+${number}\\s+${number})?\\s+(rg|g)(?=\\s|$)`,'gu');
    const last=Array.from(value.matchAll(color)).at(-1);
    if (!last || (last[4]==='rg')!==(last[2]!==undefined)) return;
    const channels=last[4]==='rg' ? last.slice(1,4).map(Number) : new Array<number>(3).fill(Number(last[1]));
    if (channels.every(channel=>Number.isFinite(channel) && channel>=0 && channel<=1)) return channels;
    return undefined;
}


function escapeLiteralString(value: string) {
    return value.replaceAll('\\', '\\\\').replaceAll('(', '\\(').replaceAll(')', '\\)');
}

function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
