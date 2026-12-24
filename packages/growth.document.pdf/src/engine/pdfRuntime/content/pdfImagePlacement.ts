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
import { isMatrix } from '@mokrew/contracts/pdf-values';
import type { PdfContentAstNode } from '../pdfTypes.js';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';

const MATRIX_TOLERANCE = 1e-7;
const NUMBER_PRECISION = 1e6;

export function pdfImageOpacityResource(node: Pick<PdfContentAstNode,'operator'|'operands'> | undefined) {
    const name = node?.operator === 'gs' && node.operands.length === 1 ? node.operands[0] : undefined;
    return isPdfName(name) && /^MokrewImageAlpha\d+$/u.test(name.value) ? name.value : undefined;
}

export function decomposePdfImagePlacement(matrix: readonly number[]) {
    if (!isMatrix(matrix)) return undefined;
    const [a, b, c, d, e, f] = matrix;
    const width = Math.hypot(a, b);
    const height = Math.hypot(c, d);
    const determinant = a * d - b * c;
    if (width <= 0 || height <= 0 || determinant === 0) return undefined;
    const flipX = determinant < 0;
    const direction = flipX ? -1 : 1;
    const cosine = a / width * direction;
    const sine = b / width * direction;
    // Use the angle between the two basis vectors. Both lengths remain
    // physical edge lengths, including for a mirrored, oblique placement.
    const parallel=(c*cosine+d*sine)/height;
    const normal=(d*cosine-c*sine)/height;
    if(!Number.isFinite(normal)||normal<MATRIX_TOLERANCE)return undefined;
    const skewX=stableNumber(Math.atan2(parallel,normal)*180/Math.PI);
    const centerX = e + (a + c) / 2;
    const centerY = f + (b + d) / 2;
    const rotation = normalizePdfImageRotation(Math.atan2(sine, cosine) * 180 / Math.PI);
    return Object.freeze({
        x: stableNumber(centerX - width / 2),
        y: stableNumber(centerY - height / 2),
        width: stableNumber(width),
        height: stableNumber(height),
        ...(rotation === 0 ? {} : { rotation }),
        ...(flipX ? { flipX: true } : {}),
        ...(skewX?{skewX}:{}),
    });
}

export function pdfImagePlacementMatrix({ x, y, width, height, rotation = 0, flipX = false, skewX = 0 }: {x:number; y:number; width:number; height:number; rotation?:number; flipX?:boolean; skewX?:number}) {
    const radians = normalizePdfImageRotation(rotation) * Math.PI / 180;
    const cosine = Math.cos(radians);
    const sine = Math.sin(radians);
    const direction = flipX ? -1 : 1;
    const a = width * cosine * direction;
    const b = width * sine * direction;
    const second=radians-skewX*Math.PI/180;
    const c = -height * Math.sin(second);
    const d = height * Math.cos(second);
    const centerX = x + width / 2;
    const centerY = y + height / 2;
    return [
        stableNumber(a), stableNumber(b), stableNumber(c), stableNumber(d),
        stableNumber(centerX - (a + c) / 2),
        stableNumber(centerY - (b + d) / 2),
    ];
}

export function normalizePdfImageRotation(rotation: number) {
    const normalized = ((rotation % 360) + 360) % 360;
    return stableNumber(Math.abs(normalized - 360) < 1 / NUMBER_PRECISION ? 0 : normalized);
}

function stableNumber(value: number) {
    const rounded = Math.round(value * NUMBER_PRECISION) / NUMBER_PRECISION;
    return Object.is(rounded, -0) ? 0 : rounded;
}
