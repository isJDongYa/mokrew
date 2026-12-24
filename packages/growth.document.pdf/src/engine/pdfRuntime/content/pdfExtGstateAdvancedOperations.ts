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
import type { PdfAdvancedExtGStateContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfHalftone } from '../graphics/pdfHalftones.js';
import { resolvePdfTransferFunction } from '../graphics/pdfTransferFunctions.js';
import { pdfDictValue as dictValue, pdfNameValue as nameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
export function resolvePdfGraphicsStateFont(objects: Map<string, PdfIndirectObject>,extGState: PdfDictValue) {
    const font = dictValue(objects,extGState,'Font');
    if (!Array.isArray(font) || font.length < 2) {
        return;
    }
    const [value,rawSize]=font;
    const size=resolvePdfValue(objects,rawSize);
    if (typeof size!=='number' || !Number.isFinite(size)) return;
    const fontReference=isPdfRef(value) ? value : undefined;
    const dictionary=fontReference ? resolvePdfValue(objects,fontReference) : undefined;
    if ((!fontReference || !isPdfDict(dictionary)) && !isPdfName(value)) return;
    const fontName=isPdfName(value) ? value.value : 'ExtGStateFont'+fontReference?.objectNumber;
    return {...(fontReference !== undefined && { fontReference }),fontName,fontSize:size};
}
export function applyPdfAdvancedExtGStateParameters(context: PdfAdvancedExtGStateContext): void {
    const { renderOps, state, objects, extGState } = context;
    const font=resolvePdfGraphicsStateFont(objects,extGState);
    if (font) context.textOperationState.textState={...context.textOperationState.textState,...font};
    const transferFunction = resolvePdfTransferFunction(objects, extGState.entries[typeof extGState.entries.TR2 === 'undefined' ? 'TR' : 'TR2']);
    if (transferFunction) {
        state.transferFunction = transferFunction;
        renderOps.push({ type: 'setTransferFunction', transferFunction });
    }
    const blackGeneration = resolvePdfTransferFunction(objects, extGState.entries[typeof extGState.entries.BG2 === 'undefined' ? 'BG' : 'BG2']);
    if (blackGeneration) {
        state.blackGeneration = blackGeneration;
        renderOps.push({ type: 'setBlackGeneration', blackGeneration });
    }
    const undercolorRemoval = resolvePdfTransferFunction(objects, extGState.entries[typeof extGState.entries.UCR2 === 'undefined' ? 'UCR' : 'UCR2'], { minimum: -1 });
    if (undercolorRemoval) {
        state.undercolorRemoval = undercolorRemoval;
        renderOps.push({ type: 'setUndercolorRemoval', undercolorRemoval });
    }
    const halftone = resolvePdfHalftone(objects, dictValue(objects, extGState, 'HT'));
    if (halftone) {
        state.halftone = halftone;
        renderOps.push({ type: 'setHalftone', halftone });
    }
    const blackPointCompensation = nameValue(dictValue(objects, extGState, 'UseBlackPtComp'));
    if (blackPointCompensation === 'ON' || blackPointCompensation === 'OFF' || blackPointCompensation === 'Default') {
        state.blackPointCompensation = blackPointCompensation;
        renderOps.push({ type: 'setBlackPointCompensation', value: blackPointCompensation });
    }
}
