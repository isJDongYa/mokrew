// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfColorOperations.mjs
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
function setPdfColor(context, isStroke, color, managedColor, ink) {
    context.state[isStroke ? 'strokeColor' : 'fillColor'] = color;
    context.state[isStroke ? 'strokeManagedColor' : 'fillManagedColor'] = managedColor;
    context.renderOps.push({ type: isStroke ? 'setStrokeColor' : 'setFillColor', color, ...(ink?{ink}:{}) });
}
function colorContextOf(context) {
    return createPdfColorContext(context.objects, context.environmentBonds, context.state.renderingIntent);
}
function applyResolvedColor(context, colorContext, isStroke, space, components) {
    const color = colorFromPdfPaintingSpace(colorContext, space, components);
    const managed = pdfSpaceUsesProfile(space) ? { space, components } : undefined;
    const ink=context.environmentBonds?.pdfInkProof?.(space,components,colorContext);
    setPdfColor(context, isStroke, color, managed, ink);
}
export function refreshPdfManagedColors(context) {
    const colorContext=colorContextOf(context);
    for (const [isStroke, managed] of [[true,context.state.strokeManagedColor],[false,context.state.fillManagedColor]]) {
        if (managed) applyResolvedColor(context,colorContext,isStroke,managed.space,managed.components);
    }
}
function initialComponents(space) {
    if (space.kind === 'DeviceCMYK' || space.kind === 'ICCBased' && space.components === 4) return [0, 0, 0, 1];
    const tint = space.kind === 'Separation' || space.kind === 'DeviceN';
    return Array.from({ length: pdfColorComponentCount(space) }, () => tint ? 1 : 0);
}
function lastPdfNameOperand(operands) {
    for (let index = operands.length - 1; index >= 0; index -= 1) {
        const operand = operands[index];
        if (isPdfName(operand)) {
            return operand.value;
        }
    }
    return null;
}
function appendPdfShadingPatternCommand(context, isStroke, operands) {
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
export function applyPdfColorOperator(context, operator, operands) {
    const deviceSpace = deviceColorOperators[operator];
    if (deviceSpace || operator === 'CS' || operator === 'cs') {
        const spaceName = deviceSpace ?? operands[0]?.value;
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
            context.state[isStroke ? 'strokeManagedColor' : 'fillManagedColor'] = undefined;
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
