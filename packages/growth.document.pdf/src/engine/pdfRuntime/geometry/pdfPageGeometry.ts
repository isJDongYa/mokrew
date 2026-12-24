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
import { isBox } from '@mokrew/contracts/pdf-values';
import { reader, shape, optional, finite } from '@mokrew/contracts/response-checks';
import type { PdfMatrix, PdfPageGeometryInput } from '../pdfTypes.js';
import { invertPdfMatrix,multiplyPdfMatrix } from './pdfGeometry.js';

export const readPdfPageGeometry = reader(shape<PdfPageGeometryInput>({
    cropBox: isBox, userUnit: optional(finite), rotation: optional(finite),
}), 'PDF page geometry');

export function pdfPageBoxSize(box: readonly number[]): { width: number; height: number } {
    const [x1 = 0, y1 = 0, x2 = 612, y2 = 792] = box;
    return {
        width: Math.abs(x2 - x1),
        height: Math.abs(y2 - y1),
    };
}
export function pdfPageViewportSize(page: PdfPageGeometryInput): { width: number; height: number } {
    const size = pdfPageBoxSize(page.cropBox);
    const userUnit = positiveUserUnit(page.userUnit);
    return page.rotation === 90 || page.rotation === 270
        ? { width: size.height * userUnit, height: size.width * userUnit }
        : { width: size.width * userUnit, height: size.height * userUnit };
}
export function pdfPageUserSpaceTransform(page: PdfPageGeometryInput): PdfMatrix {
    const [x1 = 0, y1 = 0, x2 = 612, y2 = 792] = page.cropBox;
    const width = Math.abs(x2 - x1);
    const height = Math.abs(y2 - y1);
    const userUnit = positiveUserUnit(page.userUnit);
    const matrix: PdfMatrix = page.rotation === 90
        ? [0, -1, 1, 0, -y1, width + x1]
        : page.rotation === 180
            ? [-1, 0, 0, -1, width + x1, height + y1]
            : page.rotation === 270
                ? [0, 1, -1, 0, height + y1, -x1]
                : [1, 0, 0, 1, -x1, -y1];
    const [a,b,c,d,e,f]=matrix;
    return [a*userUnit,b*userUnit,c*userUnit,d*userUnit,e*userUnit,f*userUnit];
}
function positiveUserUnit(value: number | undefined) {
    return value!==undefined && Number.isFinite(value) && value > 0 ? value : 1;
}

export function pdfPageToUserTransform(page: PdfPageGeometryInput) {
    const inverse=invertPdfMatrix(pdfPageUserSpaceTransform(page));
    if (!inverse || !inverse.every(Number.isFinite)) throw new RangeError('PDF 页面坐标不可逆');
    return inverse;
}

// A surface spans an exact page-space rectangle. Axes are measured at the
// outer pixel edges, with y down. Width/height include device rounding.
// Keep the region separate from CropBox (unrotated PDF user units).
export function pdfPageSurfaceTransforms(page: PdfPageGeometryInput,width:number,height:number,region?: readonly [number, number, number, number],left=0,top=0) {
    const viewport=pdfPageViewportSize(page);
    const [x0,y0,x1,y1]=region??[0,0,viewport.width,viewport.height];
    if (![x0,y0,x1,y1,width,height,left,top].every(Number.isFinite) || !(width>0 && height>0 && x1>x0 && y1>y0))
        throw new RangeError('PDF 输出区域必须具有有效的宽度和高度');
    const sx=width/(x1-x0), sy=height/(y1-y0);
    const pageToSurface=[sx,0,0,-sy,left-x0*sx,top+y1*sy];
    const userToSurface=multiplyPdfMatrix(pageToSurface,pdfPageUserSpaceTransform(page));
    const surfaceToPage=invertPdfMatrix(pageToSurface);
    const surfaceToUser=invertPdfMatrix(userToSurface);
    if(!surfaceToPage || !surfaceToUser || !surfaceToUser.every(Number.isFinite) || !surfaceToPage.every(Number.isFinite))
        throw new RangeError('PDF 输出表面坐标不可逆');
    return {pageToSurface,surfaceToPage,userToSurface,surfaceToUser};
}
