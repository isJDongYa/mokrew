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
import type { PdfPathState, PdfRenderOpSnapshot } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { lastPdfNumberOperands } from './pdfOperatorHelpers.js';
export function initialPdfPathState(): PdfPathState {
    return {
        pathOpen: false,
        currentPathPoint: null,
        currentSubpathStart: null,
        pendingClip: null,
    };
}
export function clearPdfPathState(state: PdfPathState): void {
    state.pathOpen = false;
    state.currentPathPoint = null;
    state.currentSubpathStart = null;
    state.pendingClip = null;
}
function finishPdfPath(renderOps: PdfRenderOpSnapshot[], state: PdfPathState, paint?: PdfRenderOpSnapshot, close = false) {
    if (!state.pathOpen) return;
    if (close) renderOps.push({ type: 'closePath' });
    if (paint) renderOps.push(paint);
    // W and W* become effective after the current path's painting operation.
    if (state.pendingClip) renderOps.push({ type: 'clip', rule: state.pendingClip });
    if (!paint) renderOps.push({ type: 'endPath' });
    clearPdfPathState(state);
}
function ensurePdfPathOpen(renderOps: PdfRenderOpSnapshot[], state: PdfPathState): void {
    if (!state.pathOpen) {
        renderOps.push({ type: 'beginPath' });
        state.pathOpen = true;
    }
}
export function applyPdfPathOperator(renderOps: PdfRenderOpSnapshot[], state: PdfPathState, operator: string, operands: PdfValue[]): boolean {
    if (operator === 'm' && operands.length >= 2) {
        const point = lastPdfNumberOperands(operands, 2);
        if (point) {
            ensurePdfPathOpen(renderOps, state);
            renderOps.push({ type: 'moveTo', x: point[0], y: point[1] });
            state.currentPathPoint = [point[0], point[1]];
            state.currentSubpathStart = [point[0], point[1]];
        }
        return true;
    }
    if (operator === 'l' && operands.length >= 2) {
        const point = lastPdfNumberOperands(operands, 2);
        if (point && state.pathOpen) {
            renderOps.push({ type: 'lineTo', x: point[0], y: point[1] });
            state.currentPathPoint = [point[0], point[1]];
        }
        return true;
    }
    if (operator === 'c' && operands.length >= 6) {
        const values = lastPdfNumberOperands(operands, 6);
        if (values && state.pathOpen) {
            renderOps.push({
                type: 'curveTo',
                start: state.currentPathPoint ? [...state.currentPathPoint] : undefined,
                x1: values[0],
                y1: values[1],
                x2: values[2],
                y2: values[3],
                x3: values[4],
                y3: values[5],
            });
            state.currentPathPoint = [values[4], values[5]];
        }
        return true;
    }
    if ((operator === 'v' || operator === 'y') && operands.length >= 4) {
        const values = lastPdfNumberOperands(operands, 4);
        if (values && state.pathOpen) {
            const [currentX = values[0], currentY = values[1]] = state.currentPathPoint ?? [];
            if (operator === 'v') {
                renderOps.push({
                    type: 'curveTo',
                    start: [currentX,currentY],
                    x1: currentX,
                    y1: currentY,
                    x2: values[0],
                    y2: values[1],
                    x3: values[2],
                    y3: values[3],
                });
            }
            else {
                renderOps.push({
                    type: 'curveTo',
                    start: [currentX,currentY],
                    x1: values[0],
                    y1: values[1],
                    x2: values[2],
                    y2: values[3],
                    x3: values[2],
                    y3: values[3],
                });
            }
            state.currentPathPoint = [values[2], values[3]];
        }
        return true;
    }
    if (operator === 'h') {
        if (!state.pathOpen) return true;
        renderOps.push({ type: 'closePath' });
        state.currentPathPoint = state.currentSubpathStart ? [...state.currentSubpathStart] : state.currentPathPoint;
        return true;
    }
    if (operator === 're' && operands.length >= 4) {
        const values = lastPdfNumberOperands(operands, 4);
        if (values) {
            ensurePdfPathOpen(renderOps, state);
            renderOps.push({
                type: 'rectangle',
                x: values[0],
                y: values[1],
                width: values[2],
                height: values[3],
            });
            state.currentPathPoint = [values[0], values[1]];
            state.currentSubpathStart = [values[0], values[1]];
        }
        return true;
    }
    if (operator === 'S') {
        finishPdfPath(renderOps, state, { type: 'stroke' });
        return true;
    }
    if (operator === 's') {
        finishPdfPath(renderOps, state, { type: 'stroke' }, true);
        return true;
    }
    if (operator === 'f' || operator === 'F') {
        finishPdfPath(renderOps, state, { type: 'fill', rule: 'nonzero' });
        return true;
    }
    if (operator === 'f*') {
        finishPdfPath(renderOps, state, { type: 'fill', rule: 'evenodd' });
        return true;
    }
    if (operator === 'B') {
        finishPdfPath(renderOps, state, { type: 'fillStroke', rule: 'nonzero' });
        return true;
    }
    if (operator === 'B*') {
        finishPdfPath(renderOps, state, { type: 'fillStroke', rule: 'evenodd' });
        return true;
    }
    if (operator === 'W') {
        if (state.pathOpen) state.pendingClip = 'nonzero';
        return true;
    }
    if (operator === 'W*') {
        if (state.pathOpen) state.pendingClip = 'evenodd';
        return true;
    }
    if (operator === 'b') {
        finishPdfPath(renderOps, state, { type: 'fillStroke', rule: 'nonzero' }, true);
        return true;
    }
    if (operator === 'b*') {
        finishPdfPath(renderOps, state, { type: 'fillStroke', rule: 'evenodd' }, true);
        return true;
    }
    if (operator === 'n') {
        finishPdfPath(renderOps, state);
        return true;
    }
    return false;
}
