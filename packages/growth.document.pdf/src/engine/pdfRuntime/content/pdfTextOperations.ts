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
import type { PdfTextOperationState } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { IDENTITY_PDF_MATRIX as IDENTITY_MATRIX, multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
import { isPdfName, } from '@mokrew/document/pdf/syntax/pdfValues';
import { lastPdfNumberOperand } from './pdfOperatorHelpers.js';
export function initialPdfTextOperationState(): PdfTextOperationState {
    return {
        textState: {
            fontName: '',
            fontSize: 12,
            leading: 0,
            charSpacing: 0,
            wordSpacing: 0,
            horizontalScale: 100,
            textRise: 0,
            renderingMode: 0,
        },
        textMatrix: [...IDENTITY_MATRIX],
        textLineMatrix: [...IDENTITY_MATRIX],
        inTextObject: false,
    };
}
export function advancePdfTextMatrix(state: PdfTextOperationState, advance: number, vertical = false): void {
    state.textMatrix = multiplyMatrix(state.textMatrix, [1, 0, 0, 1, vertical ? 0 : advance, vertical ? advance : 0]);
}
export function showNextPdfTextLine(state: PdfTextOperationState): void {
    state.textLineMatrix = multiplyMatrix(state.textLineMatrix, [1, 0, 0, 1, 0, -state.textState.leading]);
    state.textMatrix = [...state.textLineMatrix];
}
export function applyPdfTextStateOperator(state: PdfTextOperationState, operator: string, operands: PdfValue[]): boolean {
    if (operator === 'BT') {
        state.textMatrix = [...IDENTITY_MATRIX];
        state.textLineMatrix = [...IDENTITY_MATRIX];
        state.inTextObject = true;
        return true;
    }
    if (operator === 'ET') {
        state.inTextObject = false;
        return true;
    }
    if (operator === 'Tf' && operands.length >= 2) {
        const name = operands[operands.length - 2];
        const size = operands[operands.length - 1];
        const text = { ...state.textState, fontSize: typeof size === 'number' ? size : state.textState.fontSize };
        if (isPdfName(name)) {
            text.fontName = name.value;
            delete text.fontReference;
        }
        state.textState = text;
        return true;
    }
    if (operator === 'Tc') {
        const charSpacing = lastPdfNumberOperand(operands);
        if (charSpacing !== null) {
            state.textState = { ...state.textState, charSpacing };
        }
        return true;
    }
    if (operator === 'Tw') {
        const wordSpacing = lastPdfNumberOperand(operands);
        if (wordSpacing !== null) {
            state.textState = { ...state.textState, wordSpacing };
        }
        return true;
    }
    if (operator === 'Tz') {
        const horizontalScale = lastPdfNumberOperand(operands);
        if (horizontalScale !== null) {
            state.textState = { ...state.textState, horizontalScale };
        }
        return true;
    }
    if (operator === 'Ts') {
        const textRise = lastPdfNumberOperand(operands);
        if (textRise !== null) {
            state.textState = { ...state.textState, textRise };
        }
        return true;
    }
    if (operator === 'Tr') {
        const renderingMode = lastPdfNumberOperand(operands);
        if (renderingMode===0||renderingMode===1||renderingMode===2||renderingMode===3||renderingMode===4||renderingMode===5||renderingMode===6||renderingMode===7) {
            state.textState = { ...state.textState, renderingMode };
        }
        return true;
    }
    if (operator === 'TL') {
        const leading = lastPdfNumberOperand(operands);
        if (leading !== null) {
            state.textState = { ...state.textState, leading };
        }
        return true;
    }
    if ((operator === 'Td' || operator === 'TD') && operands.length >= 2) {
        const x = operands[operands.length - 2];
        const y = operands[operands.length - 1];
        if (typeof x === 'number' && typeof y === 'number') {
            if (operator === 'TD') {
                state.textState = { ...state.textState, leading: -y };
            }
            state.textLineMatrix = multiplyMatrix(state.textLineMatrix, [1, 0, 0, 1, x, y]);
            state.textMatrix = [...state.textLineMatrix];
        }
        return true;
    }
    if (operator === 'T*') {
        showNextPdfTextLine(state);
        return true;
    }
    if (operator === 'Tm' && operands.length >= 6) {
        const values = operands.slice(-6).filter((entry) => typeof entry === 'number');
        if (isMatrix(values)) {
            state.textMatrix = values;
            state.textLineMatrix = [...state.textMatrix];
        }
        return true;
    }
    return false;
}
