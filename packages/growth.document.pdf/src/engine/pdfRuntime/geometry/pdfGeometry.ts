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
import type { PdfMatrix } from '../pdfTypes.js';
export const IDENTITY_PDF_MATRIX: PdfMatrix = [1, 0, 0, 1, 0, 0];
export function multiplyPdfMatrix(left: readonly number[], right: readonly number[]): PdfMatrix {
    const [a,b,c,d,e,f] = left, [g,h,i,j,k,l] = right;
    if (a===undefined || b===undefined || c===undefined || d===undefined || e===undefined || f===undefined ||
        g===undefined || h===undefined || i===undefined || j===undefined || k===undefined || l===undefined)
        return [NaN, NaN, NaN, NaN, NaN, NaN];
    return [
        a * g + c * h,
        b * g + d * h,
        a * i + c * j,
        b * i + d * j,
        a * k + c * l + e,
        b * k + d * l + f,
    ];
}
export function invertPdfMatrix([a,b,c,d,e,f]: readonly number[]): PdfMatrix | null {
    if (a===undefined || b===undefined || c===undefined || d===undefined || e===undefined || f===undefined) return null;
    const determinant = a*d - b*c;
    if (!Number.isFinite(determinant) || determinant === 0) return null;
    return [d/determinant, -b/determinant, -c/determinant, a/determinant,
        (c*f-d*e)/determinant, (b*e-a*f)/determinant];
}
export function pdfMatrixScale(matrix: PdfMatrix): number {
    const xScale = Math.hypot(matrix[0], matrix[1]);
    const yScale = Math.hypot(matrix[2], matrix[3]);
    return Math.max(1, xScale, yScale);
}
export function isIdentityPdfMatrix(matrix: readonly number[]): boolean {
    return matrix.length===6 && matrix.every((value, index) => Math.abs(value - (index===0 || index===3 ? 1 : 0)) < Number.EPSILON);
}
