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
import { optionalField } from '@mokrew/contracts/field-values';
import { type Ink, type Rectangle, finiteArray, rgb } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAnnotationPathCommands, readPdfAnnotationPath } from '../document/pdfAnnotationPath.js';

export function validatePdfInkCommand(command: Ink, { update = false } = {}) {
    if (!update || command.inkList !== undefined) validateInkList(command.inkList);
    if (command.pressure!==undefined && !validPressure(command.pressure,command.inkList)) {
        throw new TypeError('PDF ink pressure must match each native InkList point and be within 0 through 1');
    }
    if (command.width !== undefined && (!Number.isFinite(command.width) || command.width <= 0)) {
        throw new RangeError('PDF Ink width must be positive');
    }
    if (command.color !== undefined) validateRgb(command.color);
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF Ink opacity must be a number from 0 through 1');
    }
    if (command.text !== undefined && typeof command.text !== 'string') {
        throw new TypeError('PDF Ink text must be a string');
    }
    if (update && command.inkList === undefined && command.width === undefined && command.color === undefined
        && command.opacity === undefined && command.text === undefined) {
        throw new TypeError('PDF Ink update must change inkList, width, color, opacity, or text');
    }
}

export function pdfInkStyle(command: Ink, entries: Record<string, PdfValue> = {}, resolve = (value: PdfValue | undefined)=>value, allowPath = false) {
    const border = resolve(entries.BS);
    const borderStyle = isPdfDict(border) ? border.entries : {};
    const path = allowPath && command.inkList === undefined ? readPdfAnnotationPath(entries.Path,resolve) : undefined;
    if (allowPath && entries.Path !== undefined && command.inkList === undefined && !path) {
        throw new TypeError('The PDF ink annotation has a malformed Path');
    }
    const legacy = resolve(entries.InkList);
    const savedStrokes = Array.isArray(legacy) ? legacy.map(value => resolve(value)) : undefined;
    const previous = savedStrokes?.every(finiteArray) ? savedStrokes : undefined;
    const inkList = path ? undefined : command.inkList ?? previous;
    const strokes = path ?? inkList;
    if (!path || !strokes) validateInkList(strokes);
    const width = command.width ?? (typeof borderStyle.W === 'number' && Number.isFinite(borderStyle.W) && borderStyle.W>0 ? borderStyle.W : 1);
    const savedPressure=resolve(entries.MokrewInkPressure);
    const pressure=!path ? command.pressure ?? (previous && validPressure(savedPressure,previous)
        ? command.inkList ? interpolatePressure(previous,savedPressure,command.inkList) : savedPressure : undefined) : undefined;
    const color = command.color ?? rgb(resolve(entries.C), [0.15, 0.35, 0.8]);
    const alpha = resolve(entries.CA);
    const opacity = command.opacity ?? (typeof alpha === 'number' ? alpha : 1);
    const contents = resolve(entries.Contents);
    return Object.freeze({
        ...(path !== undefined && { path }),
        ...optionalField('inkList', inkList?.map(stroke => [...stroke])),
        ...(pressure !== undefined && { pressure }),
        width,
        color,
        opacity,
        rect: pdfInkRect(strokes, pressure ? width*1.4 : width),
        text: command.text ?? (typeof contents === 'string' ? contents : ''),
    });
}

export function pdfInkRect(inkList: number[][], width = 1): Rectangle {
    const coordinates = inkList.flat();
    const xs = coordinates.filter((_value: unknown, index: number) => index % 2 === 0);
    const ys = coordinates.filter((_value: unknown, index: number) => index % 2 === 1);
    const padding = width / 2;
    return [Math.min(...xs) - padding, Math.min(...ys) - padding, Math.max(...xs) + padding, Math.max(...ys) + padding];
}

type InkAppearance = Pick<ReturnType<typeof pdfInkStyle>, 'color' | 'width' | 'opacity' | 'rect'>
    & {inkList?: number[][]; path?: number[][]; pressure?: number[][]};
function coordinate(values: number[], index: number) {
    const value = values[index];
    if (value === undefined) throw new TypeError('Missing PDF ink coordinate or pressure sample');
    return value;
}

export function createPdfInkAppearanceStream(style: InkAppearance) {
    const [left, bottom, right, top] = style.rect;
    const commands = [
        'q', '/GS0 gs', '1 J', '1 j', `${formatNumber(style.width)} w`,
        `${style.color.map(formatNumber).join(' ')} RG`,
    ];
    if (style.path) {
        for (const command of pdfAnnotationPathCommands(style.path,left,bottom,formatNumber)) commands.push(command);
        commands.push('S');
    }
    for (const [stroke,path] of (style.inkList ?? []).entries()) {
        const profile=style.pressure?.[stroke];
        if (profile) {
            for (let index=2;index<path.length;index+=2) {
                const level=Math.round((coordinate(profile, index/2-1)+coordinate(profile, index/2))*3);
                commands.push(`${formatNumber(style.width*(.4+level/6))} w`,
                    `${formatNumber(coordinate(path, index-2)-left)} ${formatNumber(coordinate(path, index-1)-bottom)} m`,
                    `${formatNumber(coordinate(path, index)-left)} ${formatNumber(coordinate(path, index+1)-bottom)} l S`);
            }
            continue;
        }
        commands.push(`${formatNumber(coordinate(path, 0) - left)} ${formatNumber(coordinate(path, 1) - bottom)} m`);
        for (let index = 2; index < path.length; index += 2) {
            commands.push(`${formatNumber(coordinate(path, index) - left)} ${formatNumber(coordinate(path, index + 1) - bottom)} l`);
        }
        commands.push('S');
    }
    commands.push('Q');
    return pdfAuthoredContentDraft(commands.join('\n'), {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1,
        BBox: [0, 0, right - left, top - bottom],
        Resources: dict({ ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: style.opacity, ca: style.opacity }) }) }),
    });
}

function validPressure(value: PdfValue | undefined, paths: number[][] | undefined): value is number[][] {
    return Array.isArray(value) && paths!==undefined && value.length===paths.length
        && value.every((row,index)=>finiteArray(row) && row.length*2===paths[index]?.length
            && row.every(sample=>sample>=0 && sample<=1));
}

function interpolatePressure(oldPaths: number[][],oldPressure: number[][],paths: number[][]) {
    const segments=oldPaths.flatMap((path,stroke)=>{
        const pressure=oldPressure[stroke];
        if (!pressure) throw new TypeError('Missing PDF ink pressure profile');
        return path.slice(2).flatMap((x,at)=>at%2 ? [] : [{
            x:coordinate(path,at),y:coordinate(path,at+1),dx:x-coordinate(path,at),dy:coordinate(path,at+3)-coordinate(path,at+1),
            start:coordinate(pressure,at/2),end:coordinate(pressure,at/2+1),
        }]);
    });
    const sample=(x: number,y: number)=>{
        let distance=Infinity,pressure=.6;
        for (const segment of segments) {
            const {dx,dy}=segment, xs=x-segment.x,ys=y-segment.y;
            const square=dx*dx+dy*dy;
            const along=square ? Math.max(0,Math.min(1,(xs*dx+ys*dy)/square)) : 0;
            const separation=(xs-along*dx)**2+(ys-along*dy)**2;
            if (separation>=distance) continue;
            distance=separation;pressure=segment.start+(segment.end-segment.start)*along;
        }
        return pressure;
    };
    return paths.map(path=>path.flatMap((x: number,index: number)=>index%2 ? [] : [sample(x,coordinate(path, index+1))]));
}

function validateInkList(value: number[][] | undefined): asserts value is number[][] {
    if (!Array.isArray(value) || value.length === 0 || value.some(path => !finiteArray(path)
        || path.length < 4 || path.length % 2 !== 0)) {
        throw new TypeError('PDF InkList must contain one or more paths of at least two finite points');
    }
}
function validateRgb(value: number[]) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError('PDF Ink color must contain three numbers from 0 through 1');
    }
}
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
