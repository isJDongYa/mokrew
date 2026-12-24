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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfResourceScope } from '../pdfTypes.js';
import type {
  PdfGraphicsStateSnapshot, PdfMatrix,
  PdfRenderOpSnapshot, PdfTilingPatternCommandContext, PdfTilingPatternSnapshot,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { colorFromOperandsForColorSpace } from '../color/pdfColorspaces.js';
import { invertPdfMatrix, isIdentityPdfMatrix, multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { resolvePdfTilingPattern } from '../graphics/pdfPatterns.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, resolvePdfValue as resolveValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { applyPdfColorOperator, refreshPdfManagedColors } from './pdfColorOperations.js';
import { applyPdfExtGState } from './pdfExtGstateOperations.js';
import { applyPdfGraphicsStateParameterOperator, applyPdfGraphicsStateStackOperator, createInitialPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
import { applyPdfPathOperator, initialPdfPathState } from './pdfPathOperations.js';
import { createPdfColorContext } from './pdfStreamContexts.js';
import { applyPdfMarkedContentVisibility, } from './pdfOptionalContentVisibility.js';
import { appendPdfInlineImage, applyPdfXObjectOperator, } from './pdfXobjectOperations.js';
import { initialPdfTextOperationState } from './pdfTextOperations.js';
function lastPdfNameOperand(operands: PdfValue[]): string | null {
    for (let index = operands.length - 1; index >= 0; index -= 1) {
        const operand = operands[index];
        if (isPdfName(operand)) {
            return operand.value;
        }
    }
    return null;
}
function resolvePatternValue(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfValue | undefined {
    return typeof value === 'undefined' ? undefined : resolveValue(objects, value);
}
function uncoloredPatternBaseColor(context: PdfTilingPatternCommandContext, activeColorSpace: string, operands: PdfValue[]): [number, number, number] | null {
    return colorFromOperandsForColorSpace(createPdfColorContext(context.objects,context.environmentBonds,context.renderingIntent), context.resources, activeColorSpace, operands);
}
function interpretPdfTilingPatternCommands(context: PdfTilingPatternCommandContext, patternResources: PdfDictValue, stream: PdfStreamValue, reference: PdfRefValue | undefined, baseColor: [number, number, number] | null, patternScope: PdfResourceScope): PdfRenderOpSnapshot[] {
    const renderOps: PdfRenderOpSnapshot[] = [];
    const graphicsStack: PdfGraphicsStateSnapshot[] = [];
    const resourceStack: PdfDictValue[] = [patternResources];
    const identityCtm: PdfMatrix = [1, 0, 0, 1, 0, 0];
    const graphicsState = createInitialPdfGraphicsState(identityCtm);
    const textOperationState = initialPdfTextOperationState();
    const pathState = initialPdfPathState();
    if (baseColor) {
        graphicsState.fillColor = [...baseColor];
        graphicsState.strokeColor = [...baseColor];
        renderOps.push({ type: 'setFillColor', color: baseColor }, { type: 'setStrokeColor', color: baseColor });
    }
    const currentResources = () => resourceStack[resourceStack.length - 1] ?? patternResources;
    let resourceScope = [patternScope];
    const processContent = (content: PdfStreamValue, _source: unknown, nestedScope: PdfResourceScope | undefined, contentRef: PdfRefValue | undefined) => {
        const previousScope = resourceScope;
        if (nestedScope) resourceScope = [...resourceScope, nestedScope];
        const contentAst = context.readContentAst(content, contentRef);
        context.observeContent?.(contentAst);
        for (const operation of contentAst.nodes) {
            context.observeOperation?.(operation, currentResources(), resourceScope);
            if (operation.operandError || !operation.supported) continue;
            if (operation.operator === 'BI' && operation.inlineImage) {
                if (context.optionalContent.isVisible() && operation.inlineImage.spans.ei) {
                    appendPdfInlineImage({
                        filePath: context.filePath,
                        pageNumber: context.pageNumber,
                        objects: context.objects,
                        renderOps,
                        images: context.images,
                        graphicsState,
                        resourceStack,
                        pathState,
                        currentResources,
                        processContent,
                        optionalContent: context.optionalContent,
                        ...optionalField('environmentBonds', context.environmentBonds),
                    }, operation.inlineImage.dict, operation.inlineImage.data);
                }
                continue;
            }
            const values = [...operation.operands];
            if (applyPdfMarkedContentVisibility(context.optionalContent, operation.operator, values, currentResources())) {
                continue;
            }
            if (!context.optionalContent.isVisible()) {
                continue;
            }
            if (operation.operator==='gs') {
                const name=lastPdfNameOperand(values);
                const before=graphicsState.renderingIntent;
                if (name) applyPdfExtGState({renderOps,state:graphicsState,textOperationState,objects:context.objects,...optionalField('environmentBonds', context.environmentBonds),
                    resources:currentResources()},name);
                if (graphicsState.renderingIntent!==before) refreshPdfManagedColors({renderOps,state:graphicsState,
                    objects:context.objects,resources:currentResources(),...optionalField('environmentBonds', context.environmentBonds)});
                continue;
            }
            if (applyPdfGraphicsStateStackOperator(renderOps, graphicsState, graphicsStack, identityCtm, operation.operator)) {
                continue;
            }
            if (applyPdfGraphicsStateParameterOperator(renderOps, graphicsState, operation.operator, values)) {
                continue;
            }
            if (applyPdfColorOperator({
                renderOps,
                state: graphicsState,
                objects: context.objects,
                ...optionalField('environmentBonds', context.environmentBonds),
                resources: currentResources(),
            }, operation.operator, values)) {
                continue;
            }
            if (applyPdfPathOperator(renderOps, pathState, operation.operator, values)) {
                continue;
            }
            applyPdfXObjectOperator({
                filePath: context.filePath,
                pageNumber: context.pageNumber,
                objects: context.objects,
                renderOps,
                images: context.images,
                graphicsState,
                resourceStack,
                pathState,
                currentResources,
                processContent,
                optionalContent: context.optionalContent,
                ...optionalField('environmentBonds', context.environmentBonds),
            }, operation.operator, values);
        }
        resourceScope = previousScope;
    };
    processContent(stream, undefined, undefined, reference);
    return renderOps.filter((command) => !(command.type === 'transform'
        && command.matrix.length >= 6
        && isIdentityPdfMatrix(command.matrix.slice(0, 6))));
}
export function appendPdfTilingPatternCommand(context: PdfTilingPatternCommandContext, activeColorSpace: string, isStroke: boolean, operands: PdfValue[]): boolean {
    const patternName = lastPdfNameOperand(operands);
    if (!patternName) {
        return false;
    }
    const patterns = dictFromValue(dictValue(context.objects, context.resources, 'Pattern'));
    const patternValue = patterns?.entries[patternName];
    const metadata = resolvePdfTilingPattern({
        resolveValue(value: PdfValue | undefined) {
            return resolvePatternValue(context.objects, value);
        },
    }, patternValue);
    if (!metadata) {
        return false;
    }
    const baseColor = metadata.paintType === 2
        ? uncoloredPatternBaseColor(context, activeColorSpace, operands)
        : null;
    if (metadata.paintType === 2 && !baseColor) {
        return false;
    }
    const patternResources = metadata.resources ?? context.resources;
    const patternScope: PdfResourceScope = {
        kind: 'tiling-pattern',
        name: patternName,
        ownsResources: Boolean(metadata.resources),
        ...(isPdfRef(patternValue) ? { objectNumber: patternValue.objectNumber, generationNumber: patternValue.generationNumber } : {}),
    };
    const currentCtmInverse = context.currentCtm ? invertPdfMatrix(context.currentCtm) : null;
    const placement = currentCtmInverse && context.patternBaseCtm
        ? multiplyPdfMatrix(currentCtmInverse, multiplyPdfMatrix(context.patternBaseCtm, metadata.matrix))
        : metadata.matrix;
    const pattern: PdfTilingPatternSnapshot = {
        patternType: 1,
        paintType: metadata.paintType,
        tilingType: metadata.tilingType,
        bbox: metadata.bbox,
        xStep: metadata.xStep,
        yStep: metadata.yStep,
        matrix: placement,
        ...(baseColor ? { baseColor } : {}),
        commands: interpretPdfTilingPatternCommands(context, patternResources, metadata.stream,
            isPdfRef(patternValue) ? patternValue : undefined, baseColor, patternScope),
    };
    context.renderOps.push({ type: isStroke ? 'setStrokeTilingPattern' : 'setFillTilingPattern', pattern });
    return true;
}
