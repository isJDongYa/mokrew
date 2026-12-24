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
import type { PdfPreviewPage } from './renderTypes.js';
export class PdfCanvasRenderError extends Error {
    code: string;
    constructor(code: string, message: string) {
        super(message);
        this.name = 'PdfCanvasRenderError';
        this.code = code;
    }
}
export const MIN_RENDER_WIDTH = 1;
export const clampPdfAlpha = (alpha: number) => (Number.isFinite(alpha) ? Math.min(1, Math.max(0, alpha)) : 1);
export const pdfBlendModeToCanvasOperation = (mode: string) => {
    switch (mode) {
        case 'Multiply':
            return 'multiply';
        case 'Screen':
            return 'screen';
        case 'Overlay':
            return 'overlay';
        case 'Darken':
            return 'darken';
        case 'Lighten':
            return 'lighten';
        case 'ColorDodge':
            return 'color-dodge';
        case 'ColorBurn':
            return 'color-burn';
        case 'HardLight':
            return 'hard-light';
        case 'SoftLight':
            return 'soft-light';
        case 'Difference':
            return 'difference';
        case 'Exclusion':
            return 'exclusion';
        case 'Hue':
            return 'hue';
        case 'Saturation':
            return 'saturation';
        case 'Color':
            return 'color';
        case 'Luminosity':
            return 'luminosity';
        case 'Normal':
        case 'Compatible':
        default:
            return 'source-over';
    }
};
export const resolvePdfCanvasBitmapSize = (page: Pick<PdfPreviewPage, 'width' | 'height'>, scale: number, devicePixelRatio = 1) => {
    const pixelScale = Math.max(Number.isFinite(scale) ? scale : 1, 0.01)
        * Math.max(Number.isFinite(devicePixelRatio) ? devicePixelRatio : 1, 1);
    // Keep the last partially covered row and column. Round-off at exact
    // integers (for example, from a transformed CropBox) adds no extra pixel.
    const cover = (n: number) => Math.max(MIN_RENDER_WIDTH, Math.ceil(n - 4 * Number.EPSILON * Math.abs(n)));
    return { width:cover(page.width * pixelScale), height:cover(page.height * pixelScale) };
};
