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
import { itemAt } from '@mokrew/contracts/field-values';
import { type Shape, type Rectangle, finiteArray, readRectangle, isRectangle, rgb } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { isPdfDict, isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfPolygonArea } from '../document/pdfAnnotationMeasurement.js';
import { pdfAnnotationPathCommands, readPdfAnnotationPath } from '../document/pdfAnnotationPath.js';
import { appendPdfMeasurementCaption, pdfShapeMeasurement, validateAnnotationCalibration } from './pdfAnnotationMeasurementEditing.js';

export const PDF_SHAPE_ANNOTATION_TYPES = Object.freeze(['Line', 'Square', 'Circle', 'Polygon', 'PolyLine']);
const lineEndings = new Set(['None', 'Square', 'Circle', 'Diamond', 'OpenArrow', 'ClosedArrow', 'Butt', 'ROpenArrow', 'RClosedArrow', 'Slash']);

export function validatePdfShapeAnnotationCommand(command: Shape, { update = false } = {}) {
    if (!update || command.shapeType !== undefined) validateShapeType(command.shapeType);
    if (!update || command.geometry !== undefined) validateGeometry(command.geometry, command.shapeType);
    if (command.width !== undefined && (!Number.isFinite(command.width) || command.width <= 0)) throw new RangeError('PDF shape annotation width must be positive');
    if (command.color !== undefined) validateRgb(command.color, 'color');
    if (command.fillColor !== undefined) validateRgb(command.fillColor, 'fillColor');
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) throw new RangeError('PDF shape annotation opacity must be from 0 through 1');
    if (command.borderStyle !== undefined && !['S', 'D'].includes(command.borderStyle)) throw new RangeError('PDF shape annotation border must be solid or dashed');
    if (command.cloudIntensity !== undefined && (command.shapeType !== 'Polygon'
        || !Number.isFinite(command.cloudIntensity) || command.cloudIntensity < 0 || command.cloudIntensity > 2)) {
        throw new RangeError('PDF polygon cloud intensity must be from 0 through 2');
    }
    if (command.lineEndings !== undefined && (!command.shapeType || !['Line', 'PolyLine'].includes(command.shapeType) || !Array.isArray(command.lineEndings)
        || command.lineEndings.length !== 2 || !command.lineEndings.every((ending: string) => lineEndings.has(ending)))) {
        throw new RangeError('PDF line endings require two supported styles on a line or open polygon');
    }
    if (command.calibration !== undefined) {
        validateShapeType(command.shapeType);
        validateAnnotationCalibration(command.calibration, command.shapeType);
    }
    if (command.text !== undefined && typeof command.text !== 'string') throw new TypeError('PDF shape annotation text must be a string');
    if (update && command.geometry === undefined && command.width === undefined && command.color === undefined
        && command.fillColor === undefined && command.opacity === undefined && command.text === undefined
        && command.lineEndings === undefined && command.borderStyle === undefined && command.calibration === undefined
        && command.cloudIntensity === undefined) throw new TypeError('PDF shape annotation update must change its geometry, appearance, or text');
}

export function pdfShapeAnnotationStyle(command: Shape, entries: Partial<Record<string, PdfValue>> = {}, resolve = (value: PdfValue | undefined)=>value, allowPath = false) {
    const shapeType = command.shapeType ?? (isPdfName(entries.Subtype) ? entries.Subtype.value : undefined);
    validateShapeType(shapeType);
    const borderStyle = isPdfDict(entries.BS) ? entries.BS.entries : {};
    const path = allowPath && command.geometry === undefined ? readPdfAnnotationPath(entries.Path,resolve) : undefined;
    if (allowPath && entries.Path !== undefined && command.geometry === undefined && !path) {
        throw new TypeError('The PDF shape annotation has a malformed Path');
    }
    const geometry = path?.flat() ?? command.geometry ?? (shapeType === 'Line' ? entries.L
        : ['Polygon', 'PolyLine'].includes(shapeType) ? entries.Vertices : entries.Rect);
    if (!path || !finiteArray(geometry)) validateGeometry(geometry, shapeType);
    if (path && (entries.Measure !== undefined || command.calibration !== undefined)) {
        throw new TypeError('Move the measured curved annotation without regenerating its calibrated appearance');
    }
    const width = command.width ?? (typeof borderStyle.W === 'number' && Number.isFinite(borderStyle.W) && borderStyle.W > 0 ? borderStyle.W : 1);
    const border = command.borderStyle ?? (isPdfName(borderStyle.S) ? borderStyle.S.value : 'S');
    const dash = border === 'D' && finiteArray(borderStyle.D) && borderStyle.D.length && borderStyle.D.every(i=>i>=0) && borderStyle.D.some(i=>i>0)
        ? [...borderStyle.D] : border === 'D' ? [4, 3] : undefined;
    const saved = entries.LE;
    const endings = command.lineEndings ?? (Array.isArray(saved) && saved.length === 2
        && isPdfName(saved[0]) && isPdfName(saved[1]) && lineEndings.has(saved[0].value) && lineEndings.has(saved[1].value)
        ? [saved[0].value, saved[1].value] : undefined);
    const resolvedEffect = resolve(entries.BE);
    const effect = isPdfDict(resolvedEffect) ? resolvedEffect.entries : {};
    const cloud = shapeType === 'Polygon' && !path ? command.cloudIntensity
        ?? (isPdfName(effect.S) && effect.S.value === 'C' && typeof effect.I==='number' && Number.isFinite(effect.I) ? Math.max(0,Math.min(2,effect.I)) : 0) : 0;
    const radius = cloud ? 3 + cloud * 4 : 0;
    const pad = endings?.some((ending: string) => ending !== 'None') ? Math.max(7, width * 4) + width / 2 : width / 2 + radius;
    const measurement = pdfShapeMeasurement(command, entries, shapeType, geometry,resolve);
    const rect = ['Line', 'Polygon', 'PolyLine'].includes(shapeType) ? vertexRect(geometry, pad) : readRectangle(geometry);
    if (!rect) throw new Error('PDF shape requires a rectangle');
    if (measurement) {
        const extra = Math.max(0, measurement.label.length * 6 + 10 - rect[2] + rect[0]) / 2;
        rect[0] -= extra; rect[2] += extra; rect[3] += 19;
    }
    return Object.freeze({
        shapeType, geometry: [...geometry], path, width, border, dash, endings,
        color: command.color ?? rgb(entries.C, [0.85, 0.2, 0.15]),
        fillColor: command.fillColor ?? rgb(entries.IC),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 1),
        fillOpacity: command.opacity ?? (typeof entries.ca === 'number' ? entries.ca : undefined),
        text: command.text ?? decodePdfTextString(entries.Contents) ?? '',
        rect, measurement, cloud, radius, clearCloud:command.cloudIntensity===0,
    });
}

export function createPdfShapeAnnotationAppearanceStream(style: ReturnType<typeof pdfShapeAnnotationStyle>) {
    const [left, bottom, right, top] = style.rect;
    const boxWidth = right - left;
    const boxHeight = top - bottom;
    const commands = ['q', '/GS0 gs', '1 J', '1 j', `${formatNumber(style.width)} w`, `${style.color.map(formatNumber).join(' ')} RG`];
    if (style.dash) commands.push(`[${style.dash.map(formatNumber).join(' ')}] 0 d`);
    if (style.fillColor) commands.push(`${style.fillColor.map(formatNumber).join(' ')} rg`);
    if (style.shapeType === 'Line') {
        if (!isRectangle(style.geometry)) throw new Error('Incomplete PDF line coordinates');
        commands.push(`${formatNumber(style.geometry[0] - left)} ${formatNumber(style.geometry[1] - bottom)} m`, `${formatNumber(style.geometry[2] - left)} ${formatNumber(style.geometry[3] - bottom)} l`, 'S');
    }
    else if (style.shapeType === 'Square') {
        const inset = style.width / 2;
        commands.push(`${formatNumber(inset)} ${formatNumber(inset)} ${formatNumber(Math.max(0, boxWidth - style.width))} ${formatNumber(Math.max(0, boxHeight - style.width))} re`, style.fillColor ? 'B' : 'S');
    }
    else if (style.shapeType === 'Circle') appendEllipse(commands, boxWidth, boxHeight, style.width, Boolean(style.fillColor));
    else if (style.path) {
        for (const command of pdfAnnotationPathCommands(style.path,left,bottom,formatNumber)) commands.push(command);
        commands.push(style.shapeType === 'Polygon' ? (style.fillColor ? 'b' : 's') : 'S');
    }
    else if (style.cloud) appendCloudOutline(commands, style, left, bottom);
    else appendVertices(commands, style.geometry, left, bottom, style.shapeType === 'Polygon', Boolean(style.fillColor));
    if (style.endings?.some((ending: string) => ending !== 'None')) {
        const start = style.path?.[0], second = style.path?.[1];
        const first = start && second ? [...start,...second.slice(0,2)] : style.geometry.slice(0, 4);
        const tail = style.path?.at(-1), previous = style.path?.at(-2);
        const last = previous && tail?.length === 2 ? [...previous.slice(-2), ...tail] : style.geometry.slice(-4);
        if (!isRectangle(first) || !isRectangle(last) || !style.endings[0] || !style.endings[1])
            throw new Error('Missing PDF line ending coordinates');
        const pigment = style.fillColor ?? style.color;
        commands.push('[] 0 d', `${pigment.map(formatNumber).join(' ')} rg`);
        paintEnding(commands, style.endings[0], first[0] - left, first[1] - bottom, first[2] - first[0], first[3] - first[1], style.width);
        paintEnding(commands, style.endings[1], last[2] - left, last[3] - bottom, last[0] - last[2], last[1] - last[3], style.width);
    }
    const caption = appendPdfMeasurementCaption(commands, style, boxWidth, boxHeight);
    commands.push('Q');
    return pdfAuthoredContentDraft(commands.join('\n'), {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1, BBox: [0, 0, boxWidth, boxHeight],
        Resources: dict({ ...caption, ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: style.opacity, ca: style.fillOpacity ?? style.opacity }) }) }),
    });
}

export function pdfShapeBorderDictionary(style: ReturnType<typeof pdfShapeAnnotationStyle>, previous: PdfValue | undefined) {
    const attributes: Record<string, PdfValue> = { ...(isPdfDict(previous) ? previous.entries : {}), Type: name('Border'), W: style.width, S: name(style.border) };
    if (style.dash) attributes.D = style.dash;
    else delete attributes.D;
    return dict(attributes);
}

export function writePdfShapeProperties(entries: Record<string, PdfValue>, style: ReturnType<typeof pdfShapeAnnotationStyle>, previousBorder = entries.BS) {
    Object.assign(entries, { Rect: style.rect, BS: pdfShapeBorderDictionary(style, previousBorder), C: style.color, CA: style.opacity });
    if (style.shapeType === 'Line') entries.L = style.geometry;
    if (['Polygon', 'PolyLine'].includes(style.shapeType) && !style.path) entries.Vertices = style.geometry;
    if (style.cloud) entries.BE = dict({ S: name('C'), I: style.cloud });
    else if (style.clearCloud) delete entries.BE;
    if (entries.ca !== undefined && style.fillOpacity !== undefined) entries.ca=style.fillOpacity;
    if (style.endings) entries.LE = style.endings.map(name);
    if (style.fillColor) entries.IC = style.fillColor;
    else delete entries.IC;
    if (style.measurement) {
        entries.Measure = style.measurement.measure;
        entries.IT = name(style.shapeType+'Dimension');
        if (style.shapeType === 'Line') { entries.Cap = true; entries.CP = name('Top'); }
    }
    const caption = style.text || style.measurement?.label;
    if (caption) {
        entries.Contents = /^[\x20-\x7e\r\n\t]*$/u.test(caption) ? caption : Buffer.from(encodePdfTextStringHex(caption),'hex').toString('latin1');
    }
    else delete entries.Contents;
    return entries;
}

function paintEnding(commands: string[], ending: string, x: number, y: number, dx: number, dy: number, width: number) {
    const length = Math.hypot(dx, dy);
    if (!length || ending === 'None') return;
    const ux = dx / length;
    const uy = dy / length;
    const size = Math.max(7, width * 4);
    commands.push('q', `${[ux, uy, -uy, ux, x, y].map(formatNumber).join(' ')} cm`);
    const rad = size * .36;
    if (ending === 'Circle') {
        commands.push(`1 0 0 1 ${formatNumber(-rad)} ${formatNumber(-rad)} cm`);
        appendEllipse(commands, rad * 2, rad * 2, 0, true);
    } else if (ending === 'Square') {
        commands.push(`${formatNumber(-rad)} ${formatNumber(-rad)} ${formatNumber(rad * 2)} ${formatNumber(rad * 2)} re B`);
    } else if (ending === 'Diamond') {
        appendVertices(commands, [-rad, 0, 0, rad, rad, 0, 0, -rad], 0, 0, true, true);
    } else if (ending === 'Butt' || ending === 'Slash') {
        const shift = ending === 'Slash' ? rad * .42 : 0;
        appendVertices(commands, [-shift, -rad, shift, rad], 0, 0, false, false);
    } else {
        const side = ending.startsWith('R') ? -size : size;
        const closed = ending.endsWith('ClosedArrow');
        appendVertices(commands, [side, -rad, 0, 0, side, rad], 0, 0, closed, closed);
    }
    commands.push('Q');
}

function appendEllipse(commands: string[], width: number, height: number, strokeWidth: number, filled: boolean) {
    const inset = strokeWidth / 2;
    const left = inset; const bottom = inset; const right = width - inset; const top = height - inset;
    const centerX = (left + right) / 2; const centerY = (bottom + top) / 2;
    const radiusX = Math.max(0, (right - left) / 2); const radiusY = Math.max(0, (top - bottom) / 2);
    const k = 0.552284749831;
    commands.push(`${formatNumber(centerX + radiusX)} ${formatNumber(centerY)} m`,
        `${formatNumber(centerX + radiusX)} ${formatNumber(centerY + radiusY * k)} ${formatNumber(centerX + radiusX * k)} ${formatNumber(centerY + radiusY)} ${formatNumber(centerX)} ${formatNumber(centerY + radiusY)} c`,
        `${formatNumber(centerX - radiusX * k)} ${formatNumber(centerY + radiusY)} ${formatNumber(centerX - radiusX)} ${formatNumber(centerY + radiusY * k)} ${formatNumber(centerX - radiusX)} ${formatNumber(centerY)} c`,
        `${formatNumber(centerX - radiusX)} ${formatNumber(centerY - radiusY * k)} ${formatNumber(centerX - radiusX * k)} ${formatNumber(centerY - radiusY)} ${formatNumber(centerX)} ${formatNumber(centerY - radiusY)} c`,
        `${formatNumber(centerX + radiusX * k)} ${formatNumber(centerY - radiusY)} ${formatNumber(centerX + radiusX)} ${formatNumber(centerY - radiusY * k)} ${formatNumber(centerX + radiusX)} ${formatNumber(centerY)} c`, filled ? 'B' : 'S');
}
function appendVertices(commands: string[], vertices: number[], left: number, bottom: number, closed: boolean, filled: boolean) {
    commands.push(`${formatNumber(itemAt(vertices, 0) - left)} ${formatNumber(itemAt(vertices, 1) - bottom)} m`);
    for (let index = 2; index < vertices.length; index += 2) {
        commands.push(`${formatNumber(itemAt(vertices, index) - left)} ${formatNumber(itemAt(vertices, index + 1) - bottom)} l`);
    }
    if (closed) commands.push('h');
    commands.push(closed && filled ? 'B' : 'S');
}

function appendCloudOutline(commands: string[], style: ReturnType<typeof pdfShapeAnnotationStyle>, left: number, bottom: number) {
    const vertices: {x:number; y:number}[] = [];
    for (let index=0; index<style.geometry.length; index+=2) {
        const x=style.geometry[index], y=style.geometry[index+1];
        if (x===undefined || y===undefined) throw new Error('Incomplete cloud polygon');
        vertices.push({x:x-left,y:y-bottom});
    }
    const signedArea = vertices.reduce((sum,point,index)=>{
        const next=itemAt(vertices, (index+1)%vertices.length);
        return sum+point.x*next.y-point.y*next.x;
    },0);
    commands.push(`${formatNumber(itemAt(vertices, 0).x)} ${formatNumber(itemAt(vertices, 0).y)} m`);
    for (const [index,point] of vertices.entries()) {
        const next=itemAt(vertices, (index+1)%vertices.length);
        const dx=next.x-point.x, dy=next.y-point.y;
        const length=Math.hypot(dx,dy);
        if (length<1e-6) continue;
        const maxScallops=Math.max(1,Math.min(128,Math.floor(6144/vertices.length)));
        const count=Math.min(maxScallops,Math.max(1,Math.ceil(length/(style.radius*2))));
        const bulge=Math.sign(signedArea)*4/3*Math.min(style.radius,length/count/2);
        const nx=dy*bulge/length, ny=-dx*bulge/length;
        for (let scallop=0; scallop<count; scallop++) {
            const x=point.x+dx*scallop/count, y=point.y+dy*scallop/count;
            const endX=point.x+dx*(scallop+1)/count, endY=point.y+dy*(scallop+1)/count;
            commands.push([x+nx,y+ny,endX+nx,endY+ny,endX,endY].map(formatNumber).join(' ')+' c');
        }
    }
    commands.push('h',style.fillColor?'B':'S');
}
function validateShapeType(value: string | undefined): asserts value is string { if (!value || !PDF_SHAPE_ANNOTATION_TYPES.includes(value)) throw new RangeError(`PDF shape annotation type must be one of ${PDF_SHAPE_ANNOTATION_TYPES.join(', ')}`); }
function validateGeometry(value: PdfValue | undefined, shapeType: string | undefined): asserts value is number[] {
    validateShapeType(shapeType);
    const vertexShape = ['Polygon', 'PolyLine'].includes(shapeType);
    const minimum = shapeType === 'Polygon' ? 6 : 4;
    if (!finiteArray(value) || value.length % 2 !== 0 || value.length < minimum
        || (!vertexShape && value.length !== 4)) {
        throw new TypeError(`PDF ${shapeType} annotation geometry must contain ${vertexShape ? `at least ${minimum}` : 'four'} finite coordinates`);
    }
    if (shapeType === 'Line' && value[0] === value[2] && value[1] === value[3]) throw new RangeError('PDF shape annotation geometry must have positive extent');
    if (['Square', 'Circle'].includes(shapeType) && (value[0] === value[2] || value[1] === value[3])) throw new RangeError('PDF shape annotation geometry must have positive extent');
    const distinct = new Set(Array.from({ length: value.length / 2 }, (_, index) => `${value[index * 2]}:${value[index * 2 + 1]}`));
    if (vertexShape && distinct.size < (shapeType === 'Polygon' ? 3 : 2)) throw new RangeError(`PDF ${shapeType} annotation requires distinct vertices`);
    if (shapeType === 'Polygon' && pdfPolygonArea(value) === 0) throw new RangeError('PDF Polygon annotation vertices must enclose a non-zero area');
}
function vertexRect(value: number[], pad: number): Rectangle {
    const xs = value.filter((_: unknown, index: number) => index % 2 === 0);
    const ys = value.filter((_: unknown, index: number) => index % 2 === 1);
    return [Math.min(...xs) - pad, Math.min(...ys) - pad, Math.max(...xs) + pad, Math.max(...ys) + pad];
}
function validateRgb(value: number[], label: string) { if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) throw new TypeError(`PDF shape annotation ${label} must contain three numbers from 0 through 1`); }
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
