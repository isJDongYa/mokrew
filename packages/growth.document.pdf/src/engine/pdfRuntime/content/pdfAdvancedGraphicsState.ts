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
import type { PdfAdvancedGraphicsState, PdfAdvancedGraphicsStateSnapshot } from '../pdfTypes.js';
export function createInitialPdfAdvancedGraphicsState(): PdfAdvancedGraphicsState {
    return {
        transferFunction: { kind: 'identity' },
        blackGeneration: { kind: 'default' },
        undercolorRemoval: { kind: 'default' },
        halftone: { kind: 'default' },
        blackPointCompensation: 'Default',
    };
}
export function snapshotPdfAdvancedGraphicsState(state: PdfAdvancedGraphicsState): PdfAdvancedGraphicsStateSnapshot {
    return {
        transferFunction: state.transferFunction,
        blackGeneration: state.blackGeneration,
        undercolorRemoval: state.undercolorRemoval,
        halftone: state.halftone,
        blackPointCompensation: state.blackPointCompensation,
    };
}
export function restorePdfAdvancedGraphicsState(state: PdfAdvancedGraphicsState, snapshot: PdfAdvancedGraphicsStateSnapshot): void {
    state.transferFunction = snapshot.transferFunction;
    state.blackGeneration = snapshot.blackGeneration;
    state.undercolorRemoval = snapshot.undercolorRemoval;
    state.halftone = snapshot.halftone;
    state.blackPointCompensation = snapshot.blackPointCompensation;
}
