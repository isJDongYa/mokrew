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
import type { PdfExtGStateContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfBlendModeFromValue, resolvePdfSoftMask, } from '../graphics/pdfTransparency.js';
import { colorFromPdfPaintingSpace, resolvePdfImageColorSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { applyPdfAdvancedExtGStateParameters } from './pdfExtGstateAdvancedOperations.js';
import { clampPdfUnitInterval } from './pdfOperatorHelpers.js';
import { applyPdfDash, applyPdfLineCap, applyPdfLineJoin, applyPdfLineWidth, applyPdfMiterLimit, } from './pdfGraphicsStateOperations.js';
import { createPdfColorContext } from './pdfStreamContexts.js';
function booleanValue(value: PdfValue | undefined): boolean | undefined {
    return typeof value === 'boolean' ? value : undefined;
}
function appendQuartzShadow(context: PdfExtGStateContext,graphics: PdfDictValue) {
    const {objects,renderOps,state,environmentBonds}=context;
    const entry=dictValue(objects,graphics,'AAPL:ST');
    if (nameValue(entry)==='None') {
        renderOps.push({type:'setQuartzShadow',shadow:null});
        return;
    }
    const style=dictFromValue(entry);
    if (!style || nameValue(dictValue(objects,style,'Subtype'))!=='Shadow') return;
    const offset=numberArray(dictValue(objects,style,'Offset'));
    const radius=numericValue(dictValue(objects,style,'Radius'));
    const components=numberArray(dictValue(objects,style,'Color'));
    if (offset?.length!==2 || radius===null || radius<0 || !components) return;
    const colorContext=createPdfColorContext(objects,environmentBonds,state.renderingIntent);
    const space=resolvePdfImageColorSpace(colorContext,dictValue(objects,style,'ColorSpace'));
    if (!space || components.length!==pdfColorComponentCount(space)+1) return;
    const color=colorFromPdfPaintingSpace(colorContext,space,components.slice(0,-1));
    if (!color?.every(Number.isFinite)) return;
    renderOps.push({type:'setQuartzShadow',shadow:{offset,radius,color,alpha:clampPdfUnitInterval(components.at(-1) ?? 1)}});
}
export function applyPdfExtGState(context: PdfExtGStateContext, name: string): void {
    const { renderOps, state, textOperationState, objects, resources, resolveSoftMaskGroupCommands, } = context;
    const extGStates = dictFromValue(dictValue(objects, resources, 'ExtGState'));
    const extGState = dictFromValue(extGStates ? dictValue(objects, extGStates, name) : undefined);
    if (!extGState) {
        return;
    }
    const lineWidth = numericValue(dictValue(objects, extGState, 'LW'));
    if (typeof lineWidth === 'number') {
        applyPdfLineWidth(renderOps, state, lineWidth);
    }
    applyPdfLineCap(renderOps, state, numericValue(dictValue(objects, extGState, 'LC')));
    applyPdfLineJoin(renderOps, state, numericValue(dictValue(objects, extGState, 'LJ')));
    const miterLimit = numericValue(dictValue(objects, extGState, 'ML'));
    if (typeof miterLimit === 'number') {
        applyPdfMiterLimit(renderOps, state, miterLimit);
    }
    const dash = dictValue(objects, extGState, 'D');
    if (Array.isArray(dash) && Array.isArray(dash[0])) {
        const dashArray = dash[0].filter((entry):entry is number => typeof entry === 'number' && Number.isFinite(entry));
        const dashPhase = typeof dash[1] === 'number' ? dash[1] : 0;
        applyPdfDash(renderOps, state, dashArray, dashPhase);
    }
    const renderingIntent = nameValue(dictValue(objects, extGState, 'RI'));
    if (renderingIntent) {
        state.renderingIntent = renderingIntent;
        renderOps.push({ type: 'setRenderingIntent', intent: renderingIntent });
    }
    const flatness = numericValue(dictValue(objects, extGState, 'FL'));
    if (flatness !== null && flatness >= 0 && flatness <= 100) {
        state.flatness = flatness;
        renderOps.push({ type: 'setFlatnessTolerance', flatness });
    }
    const smoothness = numericValue(dictValue(objects, extGState, 'SM'));
    if (typeof smoothness === 'number') {
        state.smoothness = smoothness;
        renderOps.push({ type: 'setSmoothnessTolerance', smoothness });
    }
    const strokeAdjustment = booleanValue(dictValue(objects, extGState, 'SA'));
    if (typeof strokeAdjustment === 'boolean') {
        state.strokeAdjustment = strokeAdjustment;
        renderOps.push({ type: 'setStrokeAdjustment', enabled: strokeAdjustment });
    }
    const strokeOverprint = booleanValue(dictValue(objects, extGState, 'OP'));
    const fillOverprint = booleanValue(dictValue(objects, extGState, 'op')) ?? strokeOverprint;
    const rawOverprintMode = numericValue(dictValue(objects, extGState, 'OPM'));
    const overprintMode = rawOverprintMode === 0 || rawOverprintMode === 1 ? rawOverprintMode : undefined;
    if (typeof strokeOverprint === 'boolean' || typeof fillOverprint === 'boolean' || typeof overprintMode === 'number') {
        state.strokeOverprint = strokeOverprint ?? state.strokeOverprint;
        state.fillOverprint = fillOverprint ?? state.fillOverprint;
        state.overprintMode = typeof overprintMode === 'number' ? overprintMode : state.overprintMode;
        renderOps.push({
            type: 'setOverprint',
            stroke: state.strokeOverprint,
            fill: state.fillOverprint,
            mode: state.overprintMode,
        });
    }
    const alphaSource = booleanValue(dictValue(objects, extGState, 'AIS'));
    if (typeof alphaSource === 'boolean') {
        state.alphaSource = alphaSource;
        renderOps.push({ type: 'setAlphaSource', enabled: alphaSource });
    }
    const textKnockout = booleanValue(dictValue(objects, extGState, 'TK'));
    if (typeof textKnockout === 'boolean') {
        state.textKnockout = textKnockout;
        renderOps.push({ type: 'setTextKnockout', enabled: textKnockout });
    }
    const nextBlendMode = pdfBlendModeFromValue(dictValue(objects, extGState, 'BM'));
    if (nextBlendMode && nextBlendMode !== state.blendMode) {
        state.blendMode = nextBlendMode;
        renderOps.push({ type: 'setGraphicsBlendMode', mode: state.blendMode });
    }
    const softMask = resolvePdfSoftMask(objects, dictValue(objects, extGState, 'SMask'), resolveSoftMaskGroupCommands);
    if (typeof softMask !== 'undefined') {
        state.softMask = softMask;
        renderOps.push({ type: 'setSoftMask', softMask });
    }
    applyPdfAdvancedExtGStateParameters({ renderOps, state, textOperationState, objects, extGState });
    appendQuartzShadow(context,extGState);
    const nextFillAlpha = numericValue(dictValue(objects, extGState, 'ca'));
    const nextStrokeAlpha = numericValue(dictValue(objects, extGState, 'CA'));
    if (nextFillAlpha === null && nextStrokeAlpha === null) {
        return;
    }
    state.fillAlpha = clampPdfUnitInterval(nextFillAlpha ?? state.fillAlpha);
    state.strokeAlpha = clampPdfUnitInterval(nextStrokeAlpha ?? state.strokeAlpha);
    renderOps.push({ type: 'setGraphicsAlpha', fillAlpha: state.fillAlpha, strokeAlpha: state.strokeAlpha });
}
