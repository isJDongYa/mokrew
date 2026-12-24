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
import { setOptionalField, optionalField } from '@mokrew/contracts/field-values';
import type { PdfGraphicsState, PdfGraphicsStateSnapshot, PdfMatrix, PdfRenderOpSnapshot } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { validPdfDashPattern } from './pdfContentOperands.js';
import { multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
import { pdfNameValue as nameValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { createInitialPdfAdvancedGraphicsState, restorePdfAdvancedGraphicsState, snapshotPdfAdvancedGraphicsState, } from './pdfAdvancedGraphicsState.js';
import { lastPdfNumberOperand, pdfLineCapStyle, pdfLineJoinStyle, } from './pdfOperatorHelpers.js';
export function createInitialPdfGraphicsState(initialCtm: PdfMatrix): PdfGraphicsState {
    return {
        ctm: [...initialCtm],
        lineWidth: 1,
        lineCap: 'butt',
        lineJoin: 'miter',
        miterLimit: 10,
        dashArray: [],
        dashPhase: 0,
        renderingIntent: 'RelativeColorimetric',
        flatness: 1,
        smoothness: 0,
        strokeAdjustment: false,
        strokeOverprint: false,
        fillOverprint: false,
        overprintMode: 0,
        strokeColorSpace: 'DeviceGray',
        fillColorSpace: 'DeviceGray',
        strokeColor: [0, 0, 0],
        fillColor: [0, 0, 0],
        strokeAlpha: 1,
        fillAlpha: 1,
        blendMode: 'Normal',
        alphaSource: false,
        textKnockout: true,
        softMask: null,
        ...createInitialPdfAdvancedGraphicsState(),
    };
}
export function snapshotPdfGraphicsState(state: PdfGraphicsState): PdfGraphicsStateSnapshot {
    return {
        ctm: [...state.ctm],
        lineWidth: state.lineWidth,
        lineCap: state.lineCap,
        lineJoin: state.lineJoin,
        miterLimit: state.miterLimit,
        dashArray: [...state.dashArray],
        dashPhase: state.dashPhase,
        renderingIntent: state.renderingIntent,
        flatness: state.flatness,
        smoothness: state.smoothness,
        strokeAdjustment: state.strokeAdjustment,
        strokeOverprint: state.strokeOverprint,
        fillOverprint: state.fillOverprint,
        overprintMode: state.overprintMode,
        strokeColorSpace: state.strokeColorSpace,
        fillColorSpace: state.fillColorSpace,
        strokeColor: [...state.strokeColor],
        ...optionalField('strokeColorIssue', state.strokeColorIssue),
        ...optionalField('fillColorIssue', state.fillColorIssue),
        ...optionalField('strokeManagedColor', state.strokeManagedColor),
        ...optionalField('fillManagedColor', state.fillManagedColor),
        fillColor: [...state.fillColor],
        strokeAlpha: state.strokeAlpha,
        fillAlpha: state.fillAlpha,
        blendMode: state.blendMode,
        alphaSource: state.alphaSource,
        textKnockout: state.textKnockout,
        softMask: state.softMask,
        ...snapshotPdfAdvancedGraphicsState(state),
    };
}
export function restorePdfGraphicsState(state: PdfGraphicsState, snapshot: PdfGraphicsStateSnapshot): void {
    state.ctm = [...snapshot.ctm];
    state.lineWidth = snapshot.lineWidth;
    state.lineCap = snapshot.lineCap;
    state.lineJoin = snapshot.lineJoin;
    state.miterLimit = snapshot.miterLimit;
    state.dashArray = [...snapshot.dashArray];
    state.dashPhase = snapshot.dashPhase;
    state.renderingIntent = snapshot.renderingIntent;
    state.flatness = snapshot.flatness;
    state.smoothness = snapshot.smoothness;
    state.strokeAdjustment = snapshot.strokeAdjustment;
    state.strokeOverprint = snapshot.strokeOverprint;
    state.fillOverprint = snapshot.fillOverprint;
    state.overprintMode = snapshot.overprintMode;
    state.strokeColorSpace = snapshot.strokeColorSpace;
    state.fillColorSpace = snapshot.fillColorSpace;
    state.strokeColor = [...snapshot.strokeColor];
    setOptionalField(state, 'strokeColorIssue', snapshot.strokeColorIssue);
    setOptionalField(state, 'fillColorIssue', snapshot.fillColorIssue);
    setOptionalField(state, 'strokeManagedColor', snapshot.strokeManagedColor);
    setOptionalField(state, 'fillManagedColor', snapshot.fillManagedColor);
    state.fillColor = [...snapshot.fillColor];
    state.strokeAlpha = snapshot.strokeAlpha;
    state.fillAlpha = snapshot.fillAlpha;
    state.blendMode = snapshot.blendMode;
    state.alphaSource = snapshot.alphaSource;
    state.textKnockout = snapshot.textKnockout;
    state.softMask = snapshot.softMask;
    restorePdfAdvancedGraphicsState(state, snapshot);
}
export function applyPdfLineWidth(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, value: number): void {
    if (!Number.isFinite(value) || value<0) return;
    state.lineWidth = value;
    renderOps.push({ type: 'setLineWidth', width: value });
}
export function applyPdfLineCap(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, value: number | null): void {
    const style = pdfLineCapStyle(value);
    if (style) {
        state.lineCap = style;
        renderOps.push({ type: 'setLineCap', style });
    }
}
export function applyPdfLineJoin(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, value: number | null): void {
    const style = pdfLineJoinStyle(value);
    if (style) {
        state.lineJoin = style;
        renderOps.push({ type: 'setLineJoin', style });
    }
}
export function applyPdfMiterLimit(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, value: number): void {
    if (!Number.isFinite(value) || value<1) return;
    state.miterLimit = value;
    renderOps.push({ type: 'setMiterLimit', limit: value });
}
export function applyPdfDash(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, dashArray: number[], phase: number): void {
    if (!validPdfDashPattern(dashArray) || !Number.isFinite(phase)) return;
    if (phase<0) {
        // An odd number of lengths reverses the painted and unpainted
        // intervals on the next cycle. Advance by pairs of cycles.
        const period=2*dashArray.reduce((sum,length)=>sum+length,0);
        if (!Number.isFinite(period)) return;
        phase=period ? (phase%period)+period : 0;
    }
    state.dashArray = [...dashArray];
    state.dashPhase = phase;
    renderOps.push({ type: 'setDash', dashArray: [...dashArray], phase });
}
export function applyPdfGraphicsStateStackOperator(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, stack: PdfGraphicsStateSnapshot[], initialCtm: PdfMatrix, operator: string): boolean {
    if (operator === 'q') {
        stack.push(snapshotPdfGraphicsState(state));
        renderOps.push({ type: 'save' });
        return true;
    }
    if (operator === 'Q') {
        const previous = stack.pop() ?? snapshotPdfGraphicsState(createInitialPdfGraphicsState(initialCtm));
        restorePdfGraphicsState(state, previous);
        renderOps.push({ type: 'restore' });
        return true;
    }
    return false;
}
export function applyPdfGraphicsStateParameterOperator(renderOps: PdfRenderOpSnapshot[], state: PdfGraphicsState, operator: string, operands: PdfValue[]): boolean {
    if (operator === 'cm' && operands.length >= 6) {
        const values = operands.slice(-6).filter((entry) => typeof entry === 'number');
        if (values.length === 6) {
            const matrix = values;
            state.ctm = multiplyMatrix(state.ctm, matrix);
            renderOps.push({ type: 'transform', matrix: [...matrix] });
        }
        return true;
    }
    if (operator === 'w' && operands.length >= 1) {
        const width = lastPdfNumberOperand(operands);
        if (width !== null) {
            applyPdfLineWidth(renderOps, state, width);
        }
        return true;
    }
    if (operator === 'J') {
        applyPdfLineCap(renderOps, state, lastPdfNumberOperand(operands));
        return true;
    }
    if (operator === 'j') {
        applyPdfLineJoin(renderOps, state, lastPdfNumberOperand(operands));
        return true;
    }
    if (operator === 'M') {
        const limit = lastPdfNumberOperand(operands);
        if (limit !== null) {
            applyPdfMiterLimit(renderOps, state, limit);
        }
        return true;
    }
    if (operator === 'd' && operands.length >= 2) {
        const phase = lastPdfNumberOperand(operands);
        const dash = operands.find((entry) => Array.isArray(entry));
        if (phase !== null && dash) {
            applyPdfDash(renderOps, state, dash.filter((entry):entry is number => typeof entry === 'number' && Number.isFinite(entry)), phase);
        }
        return true;
    }
    if (operator === 'ri') {
        const intent = nameValue(operands[operands.length - 1]);
        if (intent) {
            state.renderingIntent = intent;
            renderOps.push({ type: 'setRenderingIntent', intent });
        }
        return true;
    }
    if (operator === 'i') {
        const flatness = lastPdfNumberOperand(operands);
        if (flatness !== null && flatness >= 0 && flatness <= 100) {
            state.flatness = flatness;
            renderOps.push({ type: 'setFlatnessTolerance', flatness });
        }
        return true;
    }
    return false;
}
