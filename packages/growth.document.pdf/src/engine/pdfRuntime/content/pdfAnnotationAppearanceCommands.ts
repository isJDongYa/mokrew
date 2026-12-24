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
import { isBox } from '@mokrew/contracts/pdf-values';
import type {
  PdfAnnotationAppearanceCommandContext, PdfPathState,
} from '../pdfTypes.js';
import type { PdfValue, PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
import { clearPdfPathState } from './pdfPathOperations.js';
import { pdfFreeTextAppearanceProgram, pdfFreeTextStyle } from '../editing/pdfFreeTextEditing.js';
import { inheritedPdfFormFieldValue, pdfAnnotationAppearanceStream, pdfAnnotationIsVisible, pdfGeneratedFreeTextInputs } from '../document/pdfAnnotationAppearanceResolver.js';
import {pdfModelMarkupIsVisible} from '../model3d/pdfModelViewDetails.js';
import { pdfAnnotationAppearancePlacement } from '../geometry/pdfAnnotationGeometry.js';
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, pdfNumericValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { createPdfInlineImageCommand } from './pdfImageCommands.js';
import { createPdfPushButtonIconAppearance } from './pdfPushButtonIconAppearance.js';
import { pdfAnnotationEmbeddedPoster } from '../document/pdfSpecialAnnotationStructure.js';
import { pdfBlendModeFromValue, resolvePdfTransparencyGroup } from '../graphics/pdfTransparency.js';
function restorePdfPathState(target: PdfPathState, source: PdfPathState): void {
    target.pathOpen = source.pathOpen;
    target.currentPathPoint = source.currentPathPoint;
    target.currentSubpathStart = source.currentSubpathStart;
    setOptionalField(target, 'pendingClip', source.pendingClip);
}
export function normalizedRect(rect: number[]): { x: number; y: number; width: number; height: number } | null {
    if (rect.length < 4) {
        return null;
    }
    const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = rect;
    return {
        x: Math.min(x1, x2),
        y: Math.min(y1, y2),
        width: Math.abs(x2 - x1),
        height: Math.abs(y2 - y1),
    };
}
export function rgbColor(value: PdfValue | undefined): [number, number, number] | null {
    const components = pdfNumberArray(value);
    if (!components) {
        return null;
    }
    if (components.length === 1) {
        const gray = Math.max(0, Math.min(1, components[0] ?? 0));
        return [gray, gray, gray];
    }
    if (components.length === 3) {
        return [
            Math.max(0, Math.min(1, components[0] ?? 0)),
            Math.max(0, Math.min(1, components[1] ?? 0)),
            Math.max(0, Math.min(1, components[2] ?? 0)),
        ];
    }
    if (components.length === 4) {
        const [cyan = 0, magenta = 0, yellow = 0, black = 0] = components;
        return [
            Math.max(0, 1 - Math.min(1, cyan + black)),
            Math.max(0, 1 - Math.min(1, magenta + black)),
            Math.max(0, 1 - Math.min(1, yellow + black)),
        ];
    }
    return null;
}
import { appendGeneratedAnnotationAppearance } from './pdfGeneratedAnnotationAppearances.js';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
function appendEmbeddedPoster(context: PdfAnnotationAppearanceCommandContext, value: PdfValue, subtype: string, rect: number[]) {
    const stream=pdfAnnotationEmbeddedPoster(context.document,value,subtype);
    if (!isPdfStream(stream) || pdfNameValue(pdfDictValue(context.document.objects,stream.dict,'Subtype'))!=='Image') return false;
    const width=pdfNumericValue(pdfDictValue(context.document.objects,stream.dict,'Width'));
    const height=pdfNumericValue(pdfDictValue(context.document.objects,stream.dict,'Height'));
    const box=normalizedRect(rect);
    if (!box?.width || !box.height || width===null || height===null || !Number.isInteger(width) || !Number.isInteger(height)
        || width<=0 || height<=0 || width*height>4_194_304) return false;
    try {
        const image=createPdfInlineImageCommand({ ...context,objects:context.document.objects },stream.dict,stream.data);
        context.renderOps.push({type:'save'}, {type:'transform',matrix:[box.width,0,0,box.height,box.x,box.y]},
            image,{type:'restore'});
        return true;
    } catch { return false; }
}
export function appendPdfAnnotationAppearanceCommands(context: PdfAnnotationAppearanceCommandContext) {
    const { document, page } = context;
    const annotations = pdfArrayValue(resolvePdfValue(document.objects, page.dict.entries.Annots));
    const hidden = new Set<string>();
    let index = 0;
    for (const value of annotations) {
        const annotation = pdfDictFromValue(resolvePdfValue(document.objects, value));
        const subtype=pdfNameValue(pdfDictValue(document.objects, annotation, 'Subtype'));
        if (!annotation || !subtype) continue;
        index += 1;
        const id='annot:'+(isPdfRef(value) ? pdfStructureRefKey(value) : index);
        // An authored appearance can contain a stale unmasked password.
        // Never treat it as ordinary text, searchable content or a form object.
        const protectedWidget = document.agentReading && subtype==='Widget'
            && pdfNameValue(resolvePdfValue(document.objects,inheritedPdfFormFieldValue(document,annotation,'FT')))==='Tx'
            && ((pdfNumericValue(resolvePdfValue(document.objects,inheritedPdfFormFieldValue(document,annotation,'Ff'))) ?? 0) & 8192);
        if (protectedWidget || context.hideReview && !['Widget','Link','Redact'].includes(subtype)
            || context.comments === false && subtype !== 'Widget' || context.forms === false && subtype === 'Widget'
            || !pdfAnnotationIsVisible(annotation, context.usage, document.objects)
            || annotation.entries.ExData && !pdfModelMarkupIsVisible(document,annotation.entries.ExData,page)
            || !context.optionalContent.isOptionalContentVisible(annotation.entries.OC, context.currentResources())) {
            hidden.add(id);
            continue;
        }
        const rect = pdfNumberArray(pdfDictValue(document.objects, annotation, 'Rect'));
        const phase=context.usage!=='Print' && !['PrinterMark','TrapNet','Watermark'].includes(subtype)
            && context.annotationAppearance?.id===id ? context.annotationAppearance.phase : 'N';
        const authoredAppearance = pdfAnnotationAppearanceStream(document.objects, annotation, phase);
        const inputs = !authoredAppearance && subtype === 'FreeText' && pdfGeneratedFreeTextInputs(document,annotation);
        const generated = inputs && pdfFreeTextAppearanceProgram(pdfFreeTextStyle({},inputs));
        const transient: {dict:PdfDictValue} | undefined = generated ? { dict:{kind:'dict' as const,entries:generated.entries} } : undefined;
        const stored = authoredAppearance ?? (subtype === 'Widget' && rect
            ? createPdfPushButtonIconAppearance(document, annotation, rect, phase)
            : null);
        const appearance = stored ?? transient;
        const bbox = pdfNumberArray(pdfDictValue(document.objects, appearance?.dict, 'BBox'));
        if (!rect) {
            continue;
        }
        if (!appearance || !isBox(bbox)) {
            if (!appendEmbeddedPoster(context,value,subtype,rect)) appendGeneratedAnnotationAppearance(context, annotation, rect);
            continue;
        }
        if (!context.optionalContent.isOptionalContentVisible((appearance.dict.entries).OC,context.currentResources())) continue;
        const matrix = pdfAnnotationAppearancePlacement(rect, bbox, pdfNumberArray(pdfDictValue(document.objects, appearance.dict, 'Matrix')) ?? undefined,
            annotation,page,value=>resolvePdfValue(document.objects,value));
        if (!matrix) {
            continue;
        }
        const previousGraphicsState = snapshotPdfGraphicsState(context.graphicsState);
        const previousPathState = { ...context.pathState };
        const appearanceResources = pdfDictFromValue(pdfDictValue(document.objects, appearance.dict, 'Resources'))
            ?? context.currentResources();
        const blend=pdfBlendModeFromValue(pdfDictValue(document.objects,annotation,'BM')) ?? 'Normal';
        const authoredGroup=resolvePdfTransparencyGroup(document.objects,(appearance.dict.entries).Group,bbox);
        const group=authoredGroup ?? (blend!=='Normal' ? {bbox,isolated:true,knockout:false} : undefined);
        context.renderOps.push({ type: 'save' }, { type: 'transform', matrix: [...matrix] });
        context.renderOps.push({ type: 'beginPath' }, {
            type: 'rectangle',
            x: Math.min(bbox[0] ?? 0, bbox[2] ?? 0),
            y: Math.min(bbox[1] ?? 0, bbox[3] ?? 0),
            width: Math.abs((bbox[2] ?? 0) - (bbox[0] ?? 0)),
            height: Math.abs((bbox[3] ?? 0) - (bbox[1] ?? 0)),
        }, { type: 'clip', rule: 'nonzero' }, { type: 'endPath' });
        if (group) {
            context.renderOps.push({type:'setGraphicsAlpha',fillAlpha:1,strokeAlpha:1},
                {type:'setSoftMask',softMask:null},{type:'setGraphicsBlendMode',mode:blend},
                {type:'beginTransparencyGroup',group: group});
            context.graphicsState.fillAlpha=1;
            context.graphicsState.strokeAlpha=1;
            context.graphicsState.blendMode='Normal';
            context.graphicsState.softMask=null;
        }
        context.resourceStack.push(appearanceResources);
        context.graphicsState.ctm = multiplyPdfMatrix(context.graphicsState.ctm, matrix);
        clearPdfPathState(context.pathState);
        try {
            const program=generated ? generated.program : stored;
            if (program==null) continue;
            context.processContent(program, undefined, {
                kind: generated ? 'generated-annotation-appearance' : 'annotation-appearance',
            });
        }
        finally {
            context.resourceStack.pop();
            if (group) context.renderOps.push({type:'endTransparencyGroup'});
            restorePdfGraphicsState(context.graphicsState, previousGraphicsState);
            restorePdfPathState(context.pathState, previousPathState);
            context.renderOps.push({ type: 'restore' });
        }
    }
    return hidden;
}
