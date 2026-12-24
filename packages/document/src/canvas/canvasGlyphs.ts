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
import type { PdfPaintContext } from './canvasSurface.js';
import { PdfCanvasRenderError } from './canvasBasics.js';
export const unsupportedRenderOpError = (command: { type?: unknown }) => (new PdfCanvasRenderError('pdf-render-canvas.unsupported-render-op', `PDF canvas device cannot execute render operation: ${String(command.type ?? 'unknown')}.`));
export const missingGlyphResourceError = (glyphIndex: number) => (new PdfCanvasRenderError('pdf-render-canvas.glyph-resource-missing', `PDF canvas device cannot find glyph resource: ${glyphIndex}.`));
export const appendPdfGlyphPathToContext = (context: PdfPaintContext, path: number[]) => {
    for (let cursor = 0; cursor < path.length;) {
        const opcode = path[cursor++];
        if (opcode === 0) {
            context.moveTo(path[cursor++] ?? 0, path[cursor++] ?? 0);
        }
        else if (opcode === 1) {
            context.lineTo(path[cursor++] ?? 0, path[cursor++] ?? 0);
        }
        else if (opcode === 2) {
            context.bezierCurveTo(path[cursor++] ?? 0, path[cursor++] ?? 0, path[cursor++] ?? 0, path[cursor++] ?? 0, path[cursor++] ?? 0, path[cursor++] ?? 0);
        }
        else if (opcode === 3) {
            context.closePath();
        }
        else {
            throw new PdfCanvasRenderError('pdf-render-canvas.invalid-glyph-path', `PDF canvas device received an invalid glyph path opcode: ${String(opcode)}.`);
        }
    }
};
