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
import type {
  PdfImagePixelInfo, PdfImageEncodingContext, PdfImageMaskResourceSnapshot, PdfImageResourceSnapshot,
  PdfImageResourceSnapshotInput, PdfImageSoftMaskResourceSnapshot, PdfRenderOpSnapshot,
  PdfXObjectContext, PdfAstSelection, PdfContentAstNode, PdfContentOwner,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfImageEncodingContext } from './pdfStreamContexts.js';
import { pdfImageResourceId, pdfInlineImageEditName } from '../document/pdfResourceIds.js';
import { pdfImageMimeType } from '../image/pdfImageEncoding.js';
import { decodePdfImagePixels, resolvePdfImagePixelInfo, } from '../image/pdfImagePixels.js';
import { pdfImageFilters } from '../image/pdfImagePixelInfo.js';
import { resolvedColorSpaceName } from '../color/pdfColorspaces.js';
import { pdfStreamStorageDictionary, resolvePdfStreamStorage } from '../filters/pdfEmbeddedStreamData.js';
import { canonicalPdfStreamFilterName } from '../filters/pdfFilters.js';
import { resolvePdfImageMask, } from '../image/pdfImages.js';
import { pdfStencilSoftMask } from '../image/pdfImageAlpha.js';
import { pdfNameValue as nameValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, pdfStreamFromValue as streamFromValue, resolvePdfValue as resolveValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfName, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { decomposePdfImagePlacement, pdfImageOpacityResource } from './pdfImagePlacement.js';
export function createPdfImageMaskCommand(stream: PdfStreamValue,fillColor: [number, number, number],context: PdfImageEncodingContext,{external=false}={}): PdfRenderOpSnapshot | null {
    const mask = resolvePdfImageMask(context, stream);
    if (!mask) {
        return null;
    }
    const softMask = mask.softMask ?? (external && Number(context.resolve(stream.dict.entries.SMaskInData)??0)===0
        ? pdfStencilSoftMask(context,stream) : undefined);
    return {
        type: 'drawImageMask',
        ...(softMask ? {softMask} : {}),
        width: mask.width,
        height: mask.height,
        interpolate: context.resolve(stream.dict.entries.Interpolate) === true,
        color: [...fillColor],
        opaqueBit: mask.opaqueBit,
        data: mask.data.toString('base64'),
    };
}
function refSnapshot(value: PdfRefValue | null): string | undefined {
    return value ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : undefined;
}
function streamImageMaskSnapshot(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): Extract<PdfImageMaskResourceSnapshot, { kind: 'image' }> | undefined {
    const ref = isPdfRef(value) ? value : null;
    const stream = streamFromValue(resolveValue(objects, value));
    if (!stream) {
        return undefined;
    }
    const imageEncodingContext = createPdfImageEncodingContext(objects);
    const pixelInfo = resolvePdfImagePixelInfo(imageEncodingContext, stream);
    const decode = numberArray(imageEncodingContext.resolveValues(stream.dict.entries.Decode)) ?? undefined;
    const bitsPerComponent = numericValue(stream.dict.entries.BitsPerComponent) ?? pixelInfo?.bitsPerComponent;
    const colorSpace = resolvedColorSpaceName(imageEncodingContext.colorContext, stream.dict.entries.ColorSpace)
        ?? colorSpaceNameFromImageSpace(pixelInfo?.colorSpace);
    return {
        kind: 'image',
        ...optionalField('ref', refSnapshot(ref)),
        width: numericValue(stream.dict.entries.Width) ?? pixelInfo?.width ?? 0,
        height: numericValue(stream.dict.entries.Height) ?? pixelInfo?.height ?? 0,
        ...(typeof bitsPerComponent === 'number' ? { bitsPerComponent } : {}),
        ...(colorSpace ? { colorSpace } : {}),
        ...(decode ? { decode } : {}),
    };
}
function imageMaskSnapshot(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfImageMaskResourceSnapshot | undefined {
    const resolved = resolveValue(objects, value);
    const ranges = numberArray(Array.isArray(resolved) ? resolved.map(item=>resolveValue(objects,item)) : resolved);
    if (ranges) {
        return { kind: 'color-key', ranges };
    }
    return streamImageMaskSnapshot(objects, value);
}
function imageSoftMaskSnapshot(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfImageSoftMaskResourceSnapshot | undefined {
    const ref = isPdfRef(value) ? value : null;
    const stream = streamFromValue(resolveValue(objects, value));
    if (!stream) {
        return undefined;
    }
    const imageEncodingContext = createPdfImageEncodingContext(objects);
    const pixelInfo = resolvePdfImagePixelInfo(imageEncodingContext, stream);
    const decode = numberArray(imageEncodingContext.resolveValues(stream.dict.entries.Decode)) ?? undefined;
    const bitsPerComponent = numericValue(stream.dict.entries.BitsPerComponent) ?? pixelInfo?.bitsPerComponent;
    const colorSpace = resolvedColorSpaceName(imageEncodingContext.colorContext, stream.dict.entries.ColorSpace)
        ?? colorSpaceNameFromImageSpace(pixelInfo?.colorSpace);
    return {
        ...optionalField('ref', refSnapshot(ref)),
        width: numericValue(stream.dict.entries.Width) ?? pixelInfo?.width ?? 0,
        height: numericValue(stream.dict.entries.Height) ?? pixelInfo?.height ?? 0,
        ...(typeof bitsPerComponent === 'number' ? { bitsPerComponent } : {}),
        ...(colorSpace ? { colorSpace } : {}),
        ...(decode ? { decode } : {}),
    };
}
function colorSpaceNameFromImageSpace(colorSpace: PdfImagePixelInfo['colorSpace'] | undefined): string | undefined {
    return colorSpace?.kind === 'Indexed' ? `Indexed/${colorSpace.base}` : colorSpace?.kind;
}
export function createPdfImageResourceSnapshot({ filePath, pageNumber, name, stream, ref, objects, transform, edit, opacity, occurrenceId, environmentBonds, resources }: PdfImageResourceSnapshotInput): PdfImageResourceSnapshot {
    const imageEncodingContext = createPdfImageEncodingContext(objects,environmentBonds,resources);
    const { resolve, resolveValues } = imageEncodingContext;
    const renderingIntent = nameValue(resolve(stream.dict.entries.Intent));
    if (renderingIntent) imageEncodingContext.colorContext.renderingIntent=renderingIntent;
    const filters = pdfImageFilters(imageEncodingContext, stream);
    const pixelInfo = resolvePdfImagePixelInfo(imageEncodingContext, stream);
    const mimeType = pdfImageMimeType(imageEncodingContext, stream);
    const resourceId = pdfImageResourceId(name, pageNumber, ref);
    const byteLengthSource = mimeType.startsWith('image/')
        ? resolvePdfStreamStorage(objects,stream).data : imageEncodingContext.decodeStream(stream);
    const decode = numberArray(resolveValues(stream.dict.entries.Decode)) ?? undefined;
    const interpolate = resolve(stream.dict.entries.Interpolate);
    const jbigIndex = filters.findIndex(filter => canonicalPdfStreamFilterName(filter)==='JBIG2Decode');
    const stored = pdfStreamStorageDictionary(stream.dict).entries;
    const filterParams = resolve(stored.DecodeParms ?? stored.DP);
    const jbigParams = jbigIndex < 0 ? undefined : Array.isArray(filterParams) ? resolve(filterParams[jbigIndex]) : filterParams;
    const globalsRef = isPdfDict(jbigParams) ? jbigParams.entries.JBIG2Globals : undefined;
    const globals = streamFromValue(resolve(globalsRef));
    const jbig2Globals = globals ? { ...optionalField('ref', isPdfRef(globalsRef) ? refSnapshot(globalsRef) : undefined), byteLength:globals.data.length } : undefined;
    const mask = imageMaskSnapshot(objects, stream.dict.entries.Mask);
    const softMask = imageSoftMaskSnapshot(objects, stream.dict.entries.SMask);
    const bitsPerComponent = numericValue(resolve(stream.dict.entries.BitsPerComponent)) ?? pixelInfo?.bitsPerComponent;
    const colorSpace = colorSpaceNameFromImageSpace(pixelInfo?.colorSpace)
        ?? resolvedColorSpaceName(imageEncodingContext.colorContext, stream.dict.entries.ColorSpace);
    const icc=pixelInfo?.colorSpace?.kind==='ICCBased' ? pixelInfo.colorSpace : undefined;
    const declaration=icc ? resolve(stream.dict.entries.ColorSpace) : undefined;
    const profileRef=Array.isArray(declaration) && isPdfRef(declaration[1]) ? refSnapshot(declaration[1]) : undefined;
    return {
        resourceId,
        ...(icc ? {iccProfile:{
            ...(profileRef ? {ref:profileRef} : {}),
            components:icc.components,alternate:icc.alternate.kind,hasTransform:typeof icc.transform==='function',
            ...(icc.profile ? {space:icc.profile.colorSpace,version:icc.profile.version} : {}),
            ...(icc.fallbackReason ? {fallbackReason:icc.fallbackReason} : {}),
        }} : {}),
        ...optionalField('occurrenceId', occurrenceId),
        name,
        pageNumber,
        width: numericValue(resolve(stream.dict.entries.Width)) ?? pixelInfo?.width ?? 0,
        height: numericValue(resolve(stream.dict.entries.Height)) ?? pixelInfo?.height ?? 0,
        mimeType,
        byteLength: byteLengthSource.byteLength,
        filters,
        ...(typeof bitsPerComponent === 'number' ? { bitsPerComponent } : {}),
        ...(colorSpace ? { colorSpace } : {}),
        ...(decode ? { decode } : {}),
        ...(typeof interpolate === 'boolean' ? { interpolate } : {}),
        ...(renderingIntent ? { renderingIntent } : {}),
        ...(jbig2Globals ? { jbig2Globals } : {}),
        ...(mask ? { mask } : {}),
        ...(softMask ? { softMask } : {}),
        transform: [...transform],
        ...(typeof opacity === 'number' ? { opacity } : {}),
        ...(edit ? {
            editTarget: edit.target,
            editablePlacement: edit.placement,
            ...(edit.crop ? { editableCrop: edit.crop } : {}),
        } : {}),
        readImage: { pdfFilePath: filePath, resourceId },
    };
}

export function pdfImageEditContext(source: PdfContentOwner | undefined, operatorIndex: number, nodes: readonly PdfContentAstNode[], imageName: string, astSelection?: PdfAstSelection) {
    if (!source || !Number.isSafeInteger(operatorIndex)) return undefined;
    const propertiesIndex = operatorIndex - (pdfImageOpacityResource(nodes[operatorIndex - 1]) ? 1 : 0);
    const crop = pdfImageClipBeforeDraw(nodes, propertiesIndex);
    const transformOperatorIndex = propertiesIndex - (crop ? 4 : 1);
    const save = nodes[transformOperatorIndex - 1];
    const transform = nodes[transformOperatorIndex];
    const draw = nodes[operatorIndex];
    const restore = nodes[operatorIndex + 1];
    if (save?.operator !== 'q' || transform?.operator !== 'cm' || restore?.operator !== 'Q') return undefined;
    const drawName = draw?.operands.at(-1);
    const external = draw?.operator === 'Do' && isPdfName(drawName) && drawName.value === imageName;
    const inline = draw?.operator === 'BI' && Boolean(draw.inlineImage?.spans.ei) && imageName === pdfInlineImageEditName;
    const values = transform.operands;
    if (!(external || inline) || values.length !== 6 || !values.every((value): value is number => typeof value === 'number' && Number.isFinite(value))) return undefined;
    const placement = decomposePdfImagePlacement(values);
    if (!placement) return undefined;
    return Object.freeze({
        target: Object.freeze({
            streamObjectNumber: source.objectNumber,
            streamGenerationNumber: source.generationNumber,
            transformOperatorIndex,
            operatorIndex,
            ...astSelection,
            ...(astSelection && transform.meta?.nodeId ? { transformNodeId:transform.meta.nodeId } : {}),
        }),
        placement,
        ...(crop ? { crop } : {}),
    });
}

function pdfImageClipBeforeDraw(nodes: readonly PdfContentAstNode[], operatorIndex: number) {
    const rectangle = nodes[operatorIndex - 3];
    const clip = nodes[operatorIndex - 2];
    const endPath = nodes[operatorIndex - 1];
    if (rectangle?.operator !== 're' || clip?.operator !== 'W' || endPath?.operator !== 'n'
        || rectangle.operands.length !== 4 || !rectangle.operands.every((value): value is number => typeof value === 'number' && Number.isFinite(value))) return undefined;
    const [left, bottom, width, height] = rectangle.operands;
    if (left === undefined || bottom === undefined || width === undefined || height === undefined) return undefined;
    const right = 1 - left - width;
    const top = 1 - bottom - height;
    if ([left, top, right, bottom].some((value) => value < 0 || value >= 1)
        || left + right >= 1 || top + bottom >= 1) return undefined;
    return Object.freeze({
        left: stableCropNumber(left), top: stableCropNumber(top),
        right: stableCropNumber(right), bottom: stableCropNumber(bottom),
    });
}

function stableCropNumber(value: number) {
    const rounded = Math.round(value * 1_000_000) / 1_000_000;
    return Object.is(rounded, -0) ? 0 : rounded;
}
export function createPdfInlineImageCommand(context: Pick<PdfXObjectContext,'objects'|'environmentBonds'|'currentResources'|'graphicsState'>, dict: PdfDictValue, data: Buffer): PdfRenderOpSnapshot {
    const stream: PdfStreamValue = { kind: 'stream' as const, dict, data };
    const encoding = createPdfImageEncodingContext(context.objects, context.environmentBonds, context.currentResources());
    const mask = createPdfImageMaskCommand(stream, context.graphicsState.fillColor, encoding);
    if (mask) return mask;
    const pixels = decodePdfImagePixels(encoding, stream);
    return {
        type: 'drawInlineImage',
        width: pixels.width,
        height: pixels.height,
        interpolate: dict.entries.Interpolate === true,
        rgba: pixels.rgba.toString('base64'),
    };
}
export function createPdfImageCommand(context: PdfImageEncodingContext, stream: PdfStreamValue, resourceId: string, name: string): PdfRenderOpSnapshot {
    const pixelInfo = resolvePdfImagePixelInfo(context, stream);
    return {
        type: 'drawImage',
        resourceId,
        name,
        width: numericValue(context.resolve(stream.dict.entries.Width)) ?? pixelInfo?.width ?? 0,
        height: numericValue(context.resolve(stream.dict.entries.Height)) ?? pixelInfo?.height ?? 0,
        interpolate: context.resolve(stream.dict.entries.Interpolate) === true,
    };
}
