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
import { setOptionalField, omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { PdfImageEncodingContext, PdfImageResourceSnapshot, PdfPathState, PdfXObjectContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
import { resolvePdfShading } from '../graphics/pdfShadings.js';
import { resolvePdfTransparencyGroup } from '../graphics/pdfTransparency.js';
import { pdfArrayValue as arrayValue, pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfNumberArray as numberArray, pdfStreamFromValue as streamFromValue, resolvePdfValue as resolveValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfRef, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfInlineImageEditName, pdfInlineImageResourceId } from '../document/pdfResourceIds.js';
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
import { createPdfImageMaskCommand, createPdfImageCommand, createPdfImageResourceSnapshot, createPdfInlineImageCommand, } from './pdfImageCommands.js';
import { clearPdfPathState, } from './pdfPathOperations.js';
import { createPdfImageEncodingContext } from './pdfStreamContexts.js';
function restorePathState(target: PdfPathState, source: PdfPathState): void {
    target.pathOpen = source.pathOpen;
    target.currentPathPoint = source.currentPathPoint;
    target.currentSubpathStart = source.currentSubpathStart;
    setOptionalField(target, 'pendingClip', source.pendingClip);
}
function appendPdfImageMask(context: PdfXObjectContext, stream: PdfStreamValue, encoding: PdfImageEncodingContext): boolean {
    const command = createPdfImageMaskCommand(stream,context.graphicsState.fillColor,encoding,{external:true});
    if (!command) {
        return false;
    }
    context.renderOps.push(command);
    return true;
}
function imageOccurrenceId(pageNumber: number, target: import('../pdfTypes.js').PdfImageEdit['target']) {
    const anchor = target.nodeId ?? [target.streamObjectNumber,target.streamGenerationNumber,target.transformOperatorIndex].join(':');
    return `pdf-image-occurrence:${pageNumber}:${anchor}`;
}
function appendPdfImage(context: PdfXObjectContext,name: string,stream: PdfStreamValue,ref: PdfRefValue | null,{alternate=false}={}): PdfImageResourceSnapshot {
    const edit = alternate ? undefined : context.currentImageEditContext?.(name);
    const nested = !alternate && !edit && ref ? context.nestedImage?.(ref,name) : undefined;
    const occurrenceId = nested ? ['pdf-image-occurrence',context.pageNumber,nested.formPath.calls[0]?.streamIndex,
        ...nested.formPath.calls.map((call)=>call.nodeId),nested.formPath.leaf.nodeId].join('/')
        : edit ? imageOccurrenceId(context.pageNumber, edit.target)
        : `pdf-image-occurrence:${context.pageNumber}:render:${context.images.size}`;
    const image = createPdfImageResourceSnapshot(omitUndefined({
        filePath: context.filePath,
        pageNumber: context.pageNumber,
        name,
        stream,
        ref,
        objects: context.objects,
        resources: context.currentResources(),
        environmentBonds: context.environmentBonds,
        transform: context.graphicsState.ctm,
        opacity: context.graphicsState.fillAlpha,
        edit,
        occurrenceId,
    }));
    if (nested) Object.assign(image,nested);
    if (!alternate && ref && context.astSelection && Number.isInteger(context.streamIndex)) {
        const path = nested?.formPath.calls.map((edge)=>edge.nodeId) ?? [];
        image.definition = {objectNumber:ref.objectNumber,generationNumber:ref.generationNumber};
        image.instanceKey = [context.pageNumber,context.streamIndex,...path,context.astSelection.nodeId].join('/');
    }
    image.inPageResources = !alternate && context.resourceStack.length === 1;
    if (context.astSelection) image.astSelection = context.astSelection;
    const paintOrder = context.currentPaintOrder?.();
    if (paintOrder !== undefined) image.paintOrder = paintOrder;
    const hitClips=context.currentImageClips?.();
    if (hitClips===null || hitClips?.length) image.hitClips=hitClips;
    if (context.images.has(occurrenceId) && image.instanceKey) image.occurrenceId = image.instanceKey;
    const layerSources=context.optionalContent?.sources?.(stream.dict.entries.OC,context.currentResources());
    if (layerSources) image.layerSources=layerSources;
    context.images.set(image.occurrenceId ?? occurrenceId, image);
    return image;
}
function appendPdfForm(context: PdfXObjectContext, stream: PdfStreamValue, name: string, ref: PdfRefValue|null): void {
    if (context.resourceStack.length > 16) {
        const at = ref ? ref.objectNumber+' '+ref.generationNumber+' R' : '/'+name;
        throw Object.assign(new RangeError('PDF Form depth limit at '+at),
            {code:'PDF_CONTENT_LIMIT',stage:'form',at,metric:'depth',limit:16});
    }
    const formMatrix = numberArray(stream.dict.entries.Matrix);
    const previousGraphicsState = snapshotPdfGraphicsState(context.graphicsState);
    const previousPathState = { ...context.pathState };
    const ownResources = dictFromValue(dictValue(context.objects, stream.dict, 'Resources'));
    const formResources = ownResources ?? context.currentResources();
    context.renderOps.push({ type: 'save' });
    if (formMatrix && formMatrix.length >= 6) {
        const matrix = formMatrix.slice(0, 6);
        context.graphicsState.ctm = multiplyMatrix(context.graphicsState.ctm, matrix);
        context.renderOps.push({ type: 'transform', matrix: [...matrix] });
    }
    const bbox = numberArray(stream.dict.entries.BBox);
    const formBBox:[number,number,number,number]|undefined = bbox && bbox.length >= 4
        ? [bbox[0] ?? 0, bbox[1] ?? 0, bbox[2] ?? 0, bbox[3] ?? 0]
        : undefined;
    if (ref && formBBox) context.formPaint?.(ref, name, stream, formBBox, context.graphicsState.ctm);
    if (bbox && bbox.length >= 4) {
        const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = bbox;
        context.renderOps.push({ type: 'beginPath' }, {
            type: 'rectangle',
            x: Math.min(x1, x2),
            y: Math.min(y1, y2),
            width: Math.abs(x2 - x1),
            height: Math.abs(y2 - y1),
        }, { type: 'clip', rule: 'nonzero' }, { type: 'endPath' });
        clearPdfPathState(context.pathState);
    }
    const transparencyGroup = resolvePdfTransparencyGroup(context.objects, stream.dict.entries.Group, formBBox);
    if (transparencyGroup) {
        context.renderOps.push({ type: 'beginTransparencyGroup', group: transparencyGroup });
        context.graphicsState.blendMode = 'Normal';
        context.graphicsState.fillAlpha = 1;
        context.graphicsState.strokeAlpha = 1;
        context.graphicsState.softMask = null;
    }
    context.resourceStack.push(formResources);
    clearPdfPathState(context.pathState);
    context.processContent(stream, undefined, {
        kind: 'form',
        name,
        ownsResources: Boolean(ownResources),
        ...(ref ? { objectNumber: ref.objectNumber, generationNumber: ref.generationNumber } : {}),
    }, ref ?? undefined, ref ? context.formInvocation?.(ref,name,stream,formBBox,context.graphicsState.ctm) : undefined);
    context.resourceStack.pop();
    if (transparencyGroup) {
        context.renderOps.push({ type: 'endTransparencyGroup' });
    }
    restorePdfGraphicsState(context.graphicsState, previousGraphicsState);
    restorePathState(context.pathState, previousPathState);
    context.renderOps.push({ type: 'restore' });
}
function selectPdfImage(context: PdfXObjectContext,base: PdfStreamValue,baseRef: PdfRefValue | null) {
    const { optionalContent, objects } = context;
    const resources=context.currentResources();
    const baseOC=base.dict.entries.OC;
    const shown=(oc: PdfValue|undefined)=>optionalContent.isOptionalContentVisible(oc,resources);
    const normal={stream:base,ref:baseRef,alternate:false};
    const candidates=optionalContent.version>=1.3
        ? arrayValue(resolveValue(objects,base.dict.entries.Alternates)) : [];
    if (!candidates.length) return shown(baseOC) ? normal : undefined;
    const corrected=optionalContent.version>=2;
    if (baseOC!==undefined) {
        if (shown(baseOC)) return normal;
        if (corrected) return undefined;
    }

    // ISO 32000-2 Table 89 and the approved clause 8.9.5.4 errata
    // select the print default before alternate OC when the base has no OC.
    const findAlternate=(select: (entries:PdfDictValue['entries']) => boolean)=>{
        for (const raw of candidates) {
            const dict=dictFromValue(resolveValue(objects,raw));
            const ref=dict?.entries.Image;
            if (!dict || !isPdfRef(ref) || !select(dict.entries)) continue;
            const stream=streamFromValue(resolveValue(objects,ref));
            if (stream && nameValue(resolveValue(objects,stream.dict.entries.Subtype))==='Image') {
                return {stream,ref,alternate:true};
            }
        }
        return undefined;
    };
    if (baseOC===undefined && optionalContent.usage==='Print') {
        const print=findAlternate(entries=>resolveValue(objects,entries.DefaultForPrinting)===true);
        if (print) return print;
    }
    if (corrected || baseOC!==undefined && optionalContent.version>=1.5) {
        const visible=findAlternate(entries=>entries.OC!==undefined && shown(entries.OC));
        if (visible) return visible;
    }
    // ISO 32000-1 selects an alternative when the base OC is off, but never
    // falls back to that hidden base if no eligible alternate was found.
    return baseOC===undefined ? normal : undefined;
}

function appendPdfXObject(context: PdfXObjectContext, name: string): void {
    const xObjects = dictFromValue(dictValue(context.objects, context.currentResources(), 'XObject'));
    if (!xObjects) {
        return;
    }
    const rawXObject = xObjects.entries[name];
    const xObjectRef = isPdfRef(rawXObject) ? rawXObject : null;
    const stream = streamFromValue(typeof rawXObject === 'undefined' ? undefined : resolveValue(context.objects, rawXObject));
    if (!stream) {
        return;
    }
    const subtype = nameValue(stream.dict.entries.Subtype);
    if (subtype === 'Image') {
        const selected=selectPdfImage(context,stream,xObjectRef);
        if (!selected) return;
        const encoding = createPdfImageEncodingContext(context.objects, context.environmentBonds, context.currentResources());
        if (appendPdfImageMask(context,selected.stream,encoding)) {
            context.imagePaint?.(xObjectRef,context.graphicsState.ctm,context.renderOps.at(-1));
            return;
        }
        const image=appendPdfImage(context,name,selected.stream,selected.ref,selected);
        context.renderOps.push(createPdfImageCommand(encoding,selected.stream,image.resourceId,image.name));
        context.imagePaint?.(xObjectRef,context.graphicsState.ctm,context.renderOps.at(-1));
        return;
    }
    if (subtype === 'Form' && context.optionalContent.isOptionalContentVisible(stream.dict.entries.OC,context.currentResources())) {
        // PDF 1.2 §7.11.5 uses an empty, zero-area form as the PDF representation of a PostScript-only XObject.
        const entries=stream.dict.entries;
        const bbox=numberArray(entries.BBox);
        if (nameValue(entries.Subtype2)==='PS' && isPdfRef(entries.PS)
            && bbox?.length===4 && bbox.every(value=>value===0)) return;
        if (entries.OC===undefined) return appendPdfForm(context, stream, name, xObjectRef);
        context.optionalContent.beginMarkedContent([null,entries.OC],context.currentResources());
        try { appendPdfForm(context, stream, name, xObjectRef); }
        finally { context.optionalContent.endMarkedContent(); }
    }
}
function appendPdfDirectShading(context: PdfXObjectContext, name: string): boolean {
    const shadings = dictFromValue(dictValue(context.objects, context.currentResources(), 'Shading'));
    const shadingValue = shadings?.entries[name];
    const shading = resolvePdfShading(context.objects, shadingValue, context.currentResources(), context.environmentBonds, context.graphicsState.renderingIntent);
    if (!shading) {
        return false;
    }
    context.renderOps.push({ type: 'paintShading', shading });
    return true;
}
export function appendPdfInlineImage(context: PdfXObjectContext, dict: PdfDictValue, data: Buffer): void {
    const command = createPdfInlineImageCommand(context, dict, data);
    context.renderOps.push(command);
    if (command.type !== 'drawInlineImage') return;
    const edit = context.currentImageEditContext?.(pdfInlineImageEditName);
    if (!edit) return;
    const resourceId = pdfInlineImageResourceId(context.pageNumber, edit.target);
    const occurrenceId = imageOccurrenceId(context.pageNumber, edit.target);
    const hitClips=context.currentImageClips?.();
    const layerSources=context.optionalContent?.sources?.();
    context.images.set(occurrenceId, {
        ...(layerSources?{layerSources}:{}),
        resourceId,
        occurrenceId,
        ...(hitClips===null || hitClips?.length ? {hitClips} : {}),
        name: pdfInlineImageEditName,
        pageNumber: context.pageNumber,
        width: command.width,
        height: command.height,
        mimeType: 'image/png',
        filters: [],
        byteLength: data.length,
        transform: [...context.graphicsState.ctm],
        opacity: context.graphicsState.fillAlpha,
        editablePlacement: edit.placement,
        editableCrop: edit.crop,
        editTarget: edit.target,
        ...optionalField('astSelection', context.astSelection),
        ...optionalField('paintOrder', context.currentPaintOrder?.()),
        inPageResources: true,
        readImage: { pdfFilePath: context.filePath, resourceId },
    });
}
export function applyPdfXObjectOperator(context: PdfXObjectContext, operator: string, operands: PdfValue[]): boolean {
    if (operator === 'Do') {
        const name = operands[operands.length - 1];
        if (isPdfName(name)) {
            appendPdfXObject(context, name.value);
        }
        return true;
    }
    if (operator === 'sh') {
        const name = operands[operands.length - 1];
        if (isPdfName(name)) {
            appendPdfDirectShading(context, name.value);
        }
        return true;
    }
    return false;
}
