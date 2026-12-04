// @ts-nocheck
// Ported from the Echo Ink Studio PDF canvas renderer.
import { PdfCanvasRenderError } from './canvasBasics.js';
export const unsupportedRenderOpError = (command) => (new PdfCanvasRenderError('pdf-render-canvas.unsupported-render-op', `PDF canvas device cannot execute render operation: ${String(command.type ?? 'unknown')}.`));
export const missingGlyphResourceError = (glyphIndex) => (new PdfCanvasRenderError('pdf-render-canvas.glyph-resource-missing', `PDF canvas device cannot find glyph resource: ${glyphIndex}.`));
export const appendPdfGlyphPathToContext = (context, path) => {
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
