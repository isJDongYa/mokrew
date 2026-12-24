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
import type { PdfImageColorSpace } from '../pdfTypes.js';
function clampUnit(value: number): number {
    return Math.max(0, Math.min(1, value));
}
function clampRange(value: number, min: number, max: number) {
    return Math.max(min, Math.min(max, value));
}
const d65 = [0.95047, 1, 1.08883];
const bradford = [[0.8951, 0.2664, -0.1614], [-0.7502, 1.7135, 0.0367], [0.0389, -0.0685, 1.0296]];
const inverseBradford = [[0.9869929, -0.1470543, 0.1599627], [0.4323053, 0.5183603, 0.0492912], [-0.0085287, 0.0400428, 0.9684867]];
const srgbMatrix = [[3.2406,-1.5372,-0.4986],[-0.9689,1.8758,0.0415],[0.0557,-0.2040,1.0570]];
const transform = (matrix: number[][], vector: number[]) => matrix.map(row => row.reduce((value, coefficient: number, index: number) => value + coefficient * itemAt(vector,index), 0));
const d65Cones = transform(bradford, d65);
export function normalizePdfColorTriple(values: number[]): [number, number, number] {
    const [red = 0, green = red, blue = green] = values;
    return [
        clampUnit(red),
        clampUnit(green),
        clampUnit(blue),
    ];
}
export function cmykToRgb([c = 0, m = 0, y = 0, k = 0]: number[]): [number, number, number] {
    const black = clampUnit(k);
    const convert = (component:number) => 1 - Math.min(1, clampUnit(component) + black);
    return [convert(c),convert(m),convert(y)];
}
export function indexedBaseColorComponents(space: Extract<PdfImageColorSpace, {kind:'Indexed'}>, index: number) {
    const normalizedIndex = Math.max(0, Math.min(space.highValue, Math.round(index)));
    const offset = normalizedIndex * space.baseComponents;
    return Array.from({length:space.baseComponents}, (_, channel) => {
        const min = space.baseRange[channel * 2] ?? 0;
        const max = space.baseRange[channel * 2 + 1] ?? 1;
        return min + ((space.lookup[offset + channel] ?? 0) / 255) * (max - min);
    });
}
export function indexedColorToRgb(space: Extract<PdfImageColorSpace, { kind: 'Indexed' }>, index: number, intent: string): [number, number, number] {
    if (space.baseSpace) {
        return colorFromAlternateComponents(space.baseSpace, indexedBaseColorComponents(space, index), intent);
    }
    const normalizedIndex = Math.max(0, Math.min(space.highValue, Math.round(index)));
    const baseChannels = space.base === 'DeviceGray' ? 1 : space.base === 'DeviceCMYK' ? 4 : 3;
    const offset = normalizedIndex * baseChannels;
    if (space.base === 'DeviceGray') {
        const gray = (space.lookup[offset] ?? 0) / 255;
        return [gray, gray, gray];
    }
    if (space.base === 'DeviceCMYK') {
        return cmykToRgb([
            (space.lookup[offset] ?? 0) / 255,
            (space.lookup[offset + 1] ?? 0) / 255,
            (space.lookup[offset + 2] ?? 0) / 255,
            (space.lookup[offset + 3] ?? 0) / 255,
        ]);
    }
    return [
        (space.lookup[offset] ?? 0) / 255,
        (space.lookup[offset + 1] ?? 0) / 255,
        (space.lookup[offset + 2] ?? 0) / 255,
    ];
}
function inverseLabFunction(value: number): number {
    const delta = 6 / 29;
    return value > delta
        ? value ** 3
        : 3 * (delta ** 2) * (value - (4 / 29));
}
function linearRgbToSrgb(value: number): number {
    const clamped = clampUnit(value);
    return clamped <= 0.0031308
        ? 12.92 * clamped
        : (1.055 * (clamped ** (1 / 2.4))) - 0.055;
}
export function labToRgb(space: Extract<PdfImageColorSpace, { kind: 'Lab' }>, components: number[]): [number, number, number] {
    const [lightness, a, b] = [clampRange(components[0] ?? 0, 0, 100),
        clampRange(components[1] ?? 0, space.range[0],space.range[1]),
        clampRange(components[2] ?? 0, space.range[2],space.range[3])];
    const fy = (lightness + 16) / 116;
    const fx = fy + (a / 500);
    const fz = fy - (b / 200);
    return pdfXyzToRgb([space.whitePoint[0] * inverseLabFunction(fx),space.whitePoint[1] * inverseLabFunction(fy),space.whitePoint[2] * inverseLabFunction(fz)], space.whitePoint);
}
export function pdfXyzToRgb(xyz: number[], whitePoint: number[]) {
    const whiteCones = transform(bradford, whitePoint);
    const cones = transform(bradford, xyz);
    const adapted = transform(inverseBradford, cones.map((cone: number,index: number) => { const white=whiteCones[index]; return white!==undefined && white>0 ? cone*itemAt(d65Cones,index)/white : cone; }));
    return normalizePdfColorTriple(transform(srgbMatrix, adapted).map(linearRgbToSrgb));
}
function calibratedToRgb(space: Extract<PdfImageColorSpace, {kind:'CalGray' | 'CalRGB'}>, components: number[]) {
    if (space.kind === 'CalGray') {
        const gray = clampUnit(components[0] ?? 0) ** space.gamma;
        return pdfXyzToRgb(space.whitePoint.map((channel: number)=>channel * gray), space.whitePoint);
    }
    const [a=0,b=0,c=0] = space.gamma.map((gamma: number,index: number) => clampUnit(components[index] ?? 0) ** gamma);
    const xyz = [0, 1, 2].map(index => (space.matrix[index] ?? 0) * a + (space.matrix[index+3] ?? 0) * b + (space.matrix[index+6] ?? 0) * c);
    return pdfXyzToRgb(xyz, space.whitePoint);
}
export function colorFromAlternateComponents(space: PdfImageColorSpace | null, components: number[], intent = 'RelativeColorimetric'): [number, number, number] {
    if (!space) {
        return normalizePdfColorTriple(components);
    }
    if (space.kind === 'DeviceRGB') {
        return normalizePdfColorTriple(components.slice(0, 3));
    }
    if (space.kind === 'DeviceGray') {
        const gray = Math.max(0, Math.min(1, components[0] ?? 0));
        return [gray, gray, gray];
    }
    if (space.kind === 'DeviceCMYK') {
        return cmykToRgb(components);
    }
    if (space.kind === 'Lab') {
        return labToRgb(space, components);
    }
    if (space.kind === 'CalGray' || space.kind === 'CalRGB') {
        return calibratedToRgb(space, components);
    }
    if (space.kind === 'ICCBased') {
        const ranges = components.map((value,index) => clampRange(value, space.range[index*2] ?? 0, space.range[index*2+1] ?? 1));
        const rgb=space.transform?.(ranges,intent);
        if (rgb && rgb[0]!==undefined && rgb[1]!==undefined && rgb[2]!==undefined) return [rgb[0],rgb[1],rgb[2]];
        return colorFromAlternateComponents(space.alternate, ranges, intent);
    }
    return indexedColorToRgb(space, components[0] ?? 0, intent);
}
export function colorFromRawOperands(operands: unknown[]): [number, number, number] | null {
    const numbers = operands.filter((entry):entry is number => typeof entry === 'number' && Number.isFinite(entry));
    if (numbers.length >= 4) {
        return cmykToRgb(numbers.slice(-4));
    }
    if (numbers.length >= 3) {
        const [red = 0, green = 0, blue = 0] = numbers.slice(-3);
        return [red, green, blue];
    }
    if (numbers.length >= 1) {
        const gray = numbers[numbers.length - 1] ?? 0;
        return [gray, gray, gray];
    }
    return null;
}
