import type { PdfEditParameters } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAnnotationPathCommands, readPdfAnnotationPath } from '../document/pdfAnnotationPath.js';

export function validatePdfInkCommand(command: PdfEditParameters, { update = false } = {}) {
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

export function pdfInkStyle(command: PdfEditParameters, entries: Record<string, any> = {}, resolve = (value: any)=>value, allowPath = false) {
    const border = resolve(entries.BS);
    const borderStyle = isPdfDict(border) ? border.entries : {};
    const path = allowPath && command.inkList === undefined ? readPdfAnnotationPath(entries.Path,resolve) : undefined;
    if (allowPath && entries.Path !== undefined && command.inkList === undefined && !path) {
        throw new TypeError('The PDF ink annotation has a malformed Path');
    }
    const legacy = resolve(entries.InkList);
    const inkList = path ? undefined : command.inkList ?? (Array.isArray(legacy) ? legacy.map(resolve) : legacy);
    if (!path) validateInkList(inkList);
    const width = command.width ?? (Number.isFinite(borderStyle.W) && (borderStyle.W! as number) > 0 ? borderStyle.W : 1);
    const savedPressure=resolve(entries.MokrewInkPressure);
    const previous=Array.isArray(legacy) ? legacy.map(resolve) : undefined;
    const pressure=!path ? command.pressure ?? (validPressure(savedPressure,previous)
        ? command.inkList ? interpolatePressure(previous,savedPressure,inkList) : savedPressure : undefined) : undefined;
    const color = command.color ?? rgb(resolve(entries.C), [0.15, 0.35, 0.8]);
    const opacity = command.opacity ?? (typeof resolve(entries.CA) === 'number' ? resolve(entries.CA) : 1);
    const contents = resolve(entries.Contents);
    return Object.freeze({
        path,
        inkList: inkList?.map((stroke: any) => [...stroke]),
        pressure,
        width,
        color,
        opacity,
        rect: pdfInkRect(path ?? inkList, pressure ? width*1.4 : width),
        text: command.text ?? (typeof contents === 'string' ? contents : ''),
    });
}

export function pdfInkRect(inkList: any[], width = 1) {
    const coordinates = inkList.flat();
    const xs = coordinates.filter((_value: unknown, index: number) => index % 2 === 0);
    const ys = coordinates.filter((_value: unknown, index: number) => index % 2 === 1);
    const padding = width / 2;
    return [Math.min(...xs) - padding, Math.min(...ys) - padding, Math.max(...xs) + padding, Math.max(...ys) + padding];
}

export function createPdfInkAppearanceStream(style: Record<string, any>) {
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
                const level=Math.round((profile[index/2-1]+profile[index/2])*3);
                commands.push(`${formatNumber(style.width*(.4+level/6))} w`,
                    `${formatNumber(path[index-2]-left)} ${formatNumber(path[index-1]-bottom)} m`,
                    `${formatNumber(path[index]-left)} ${formatNumber(path[index+1]-bottom)} l S`);
            }
            continue;
        }
        commands.push(`${formatNumber(path[0] - left)} ${formatNumber(path[1] - bottom)} m`);
        for (let index = 2; index < path.length; index += 2) {
            commands.push(`${formatNumber(path[index] - left)} ${formatNumber(path[index + 1] - bottom)} l`);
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

function validPressure(value: any[],paths: any[] | undefined) {
    return Array.isArray(value) && Array.isArray(paths) && value.length===paths.length
        && value.every((row,index)=>Array.isArray(row) && Array.isArray(paths[index]) && row.length*2===paths[index].length
            && row.every(sample=>Number.isFinite(sample) && sample>=0 && sample<=1));
}

function interpolatePressure(oldPaths: number[][] | undefined,oldPressure: any,paths: number[][]) {
    const segments=oldPaths!.flatMap((path,stroke)=>path.slice(2).flatMap((x: number,at: number)=>at%2 ? [] : [{
        x:path[at]!,y:path[at+1]!,dx:x-path[at]!,dy:path[at+3]!-path[at+1]!,
        start:oldPressure[stroke][at/2],end:oldPressure[stroke][at/2+1],
    }]));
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
    return paths.map(path=>path.flatMap((x: number,index: number)=>index%2 ? [] : [sample(x,path[index+1]!)]));
}

function validateInkList(value: any[]) {
    if (!Array.isArray(value) || value.length === 0 || value.some((path) => !Array.isArray(path)
        || path.length < 4 || path.length % 2 !== 0 || path.some((coordinate) => !Number.isFinite(coordinate)))) {
        throw new TypeError('PDF InkList must contain one or more paths of at least two finite points');
    }
}
function validateRgb(value: any[]) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError('PDF Ink color must contain three numbers from 0 through 1');
    }
}
function rgb(value: any[], fallback: number[]) { return Array.isArray(value) && value.length === 3 && value.every(Number.isFinite) ? [...value] : [...fallback]; }
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
