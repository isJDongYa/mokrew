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
import { setOptionalField } from '@mokrew/contracts/field-values';
import type { PdfColorContext, PdfColorOperatorContext, PdfPaintingColorSpace, PdfManagedColor, PdfEnvironment } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfShadingPattern } from '../graphics/pdfShadings.js';
import { colorFromOperandsForColorSpace, colorFromPdfPaintingSpace, pdfSpaceUsesProfile, resolvePdfPaintingColorSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { pdfDictFromValue, pdfDictValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfColorContext } from './pdfStreamContexts.js';
const deviceColorOperators = {
    G: 'DeviceGray', g: 'DeviceGray',
    RG: 'DeviceRGB', rg: 'DeviceRGB',
    K: 'DeviceCMYK', k: 'DeviceCMYK',
};
function setPdfColor(context: PdfColorOperatorContext, isStroke: boolean, color: [number, number, number], managedColor?: PdfManagedColor, ink?: ReturnType<NonNullable<PdfEnvironment['pdfInkProof']>>) {
    context.state[isStroke ? 'strokeColor' : 'fillColor'] = color;
    setOptionalField(context.state, isStroke ? 'strokeManagedColor' : 'fillManagedColor', managedColor);
    context.renderOps.push({ type: isStroke ? 'setStrokeColor' : 'setFillColor', color, ...(ink?{ink}:{}) });
}
function colorContextOf(context: PdfColorOperatorContext) {
    return createPdfColorContext(context.objects, context.environmentBonds, context.state.renderingIntent);
}
function applyResolvedColor(context: PdfColorOperatorContext, colorContext: PdfColorContext, isStroke: boolean, space: PdfPaintingColorSpace, components: PdfValue[]) {
    if (!components.every((value): value is number => typeof value === 'number')) throw new TypeError('Invalid PDF color components');
    const color = colorFromPdfPaintingSpace(colorContext, space, components);
    const managed = pdfSpaceUsesProfile(space) ? { space, components } : undefined;
    const ink=context.environmentBonds?.pdfInkProof?.(space,components,colorContext);
    setPdfColor(context, isStroke, color, managed, ink);
}
export function refreshPdfManagedColors(context: PdfColorOperatorContext) {
    const colorContext=colorContextOf(context);
    for (const [isStroke, managed] of [[true,context.state.strokeManagedColor],[false,context.state.fillManagedColor]] as const) {
        if (managed) applyResolvedColor(context,colorContext,isStroke,managed.space,managed.components);
    }
}
function initialComponents(space: PdfPaintingColorSpace) {
    if (space.kind === 'DeviceCMYK' || space.kind === 'ICCBased' && space.components === 4) return [0, 0, 0, 1];
    const tint = space.kind === 'Separation' || space.kind === 'DeviceN';
    return Array.from({ length: pdfColorComponentCount(space) }, () => tint ? 1 : 0);
}
function lastPdfNameOperand(operands: PdfValue[]): string | null {
    for (let index = operands.length - 1; index >= 0; index -= 1) {
        const operand = operands[index];
        if (isPdfName(operand)) {
            return operand.value;
        }
    }
    return null;
}
function appendPdfShadingPatternCommand(context: PdfColorOperatorContext, isStroke: boolean, operands: PdfValue[]): void {
    const patternName = lastPdfNameOperand(operands);
    if (!patternName) {
        return;
    }
    const patterns = pdfDictFromValue(pdfDictValue(context.objects, context.resources, 'Pattern'));
    const patternValue = patterns?.entries[patternName];
    const shading = resolvePdfShadingPattern(context.objects, patternValue, context.resources, context.environmentBonds,
        context.state.renderingIntent, context.patternBaseCtm);
    if (!shading) {
        return;
    }
    context.renderOps.push({ type: isStroke ? 'setStrokeShading' : 'setFillShading', shading });
}
export function applyPdfColorOperator(context: PdfColorOperatorContext, operator: string, operands: PdfValue[]): boolean {
    const deviceSpace = operator==='g'||operator==='G'||operator==='k'||operator==='K'||operator==='rg'||operator==='RG' ? deviceColorOperators[operator] : undefined;
    if (deviceSpace || operator === 'CS' || operator === 'cs') {
        const spaceName = deviceSpace ?? (isPdfName(operands[0]) ? operands[0].value : undefined);
        if (typeof spaceName === 'string') {
            const isStroke = operator.toUpperCase() === operator;
            const colorContext = colorContextOf(context);
            const colorSpace = resolvePdfPaintingColorSpace(colorContext, context.resources, spaceName);
            context.state[isStroke ? 'strokeColorSpace' : 'fillColorSpace'] = spaceName;
            if (colorSpace) {
                const components = deviceSpace ? operands : initialComponents(colorSpace);
                applyResolvedColor(context,colorContext,isStroke,colorSpace,components);
            }
        }
        return true;
    }
    if ((operator === 'SC' || operator === 'sc' || operator === 'SCN' || operator === 'scn') && operands.length >= 1) {
        const isStroke = operator.startsWith('SC');
        const activeColorSpace = isStroke ? context.state.strokeColorSpace : context.state.fillColorSpace;
        const colorContext = colorContextOf(context);
        const resolvedColorSpace = resolvePdfPaintingColorSpace(colorContext, context.resources, activeColorSpace);
        if (resolvedColorSpace?.kind === 'Pattern') {
            delete context.state[isStroke ? 'strokeManagedColor' : 'fillManagedColor'];
            if (context.appendPatternCommand?.({ activeColorSpace, isStroke, operands })) {
                return true;
            }
            appendPdfShadingPatternCommand(context, isStroke, operands);
            return true;
        }
        if (resolvedColorSpace) {
            const components=operands.filter(value=>typeof value==='number' && Number.isFinite(value));
            applyResolvedColor(context,colorContext,isStroke,resolvedColorSpace,components);
        }
        else {
            const color=colorFromOperandsForColorSpace(colorContext,context.resources,activeColorSpace,operands);
            if (color) setPdfColor(context,isStroke,color);
        }
        return true;
    }
    return false;
}
