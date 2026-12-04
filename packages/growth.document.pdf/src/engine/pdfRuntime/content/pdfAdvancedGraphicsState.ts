// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfAdvancedGraphicsState.mjs
export function createInitialPdfAdvancedGraphicsState() {
    return {
        transferFunction: { kind: 'identity' },
        blackGeneration: { kind: 'default' },
        undercolorRemoval: { kind: 'default' },
        halftone: { kind: 'default' },
        blackPointCompensation: 'Default',
    };
}
export function snapshotPdfAdvancedGraphicsState(state) {
    return {
        transferFunction: state.transferFunction,
        blackGeneration: state.blackGeneration,
        undercolorRemoval: state.undercolorRemoval,
        halftone: state.halftone,
        blackPointCompensation: state.blackPointCompensation,
    };
}
export function restorePdfAdvancedGraphicsState(state, snapshot) {
    state.transferFunction = snapshot.transferFunction;
    state.blackGeneration = snapshot.blackGeneration;
    state.undercolorRemoval = snapshot.undercolorRemoval;
    state.halftone = snapshot.halftone;
    state.blackPointCompensation = snapshot.blackPointCompensation;
}
