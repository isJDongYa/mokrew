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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfPageModel } from '../pdfTypes.js';
import type { PdfStreamValue, PdfValue, PdfDictValue, PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { parsePdfImageResourceId, sanitizePdfResourceToken } from '../document/pdfResourceIds.js';
import { createPdfAuthoredContentStreamAst } from '../document/pdfDocumentAst.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { appendPdfPageContent, samePdfRef } from './pdfSessionMutationValues.js';
import { pdfDict, pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { compressPdfImageSamples, decodePdfImportedPng } from './pdfPngImport.js';
import { inflateSync } from 'node:zlib';
import { createPdfImageEncodingContext } from '../content/pdfStreamContexts.js';
import { pdfImageAlphaMask,pdfImageSamplesAreColorKeyed } from '../image/pdfImageAlpha.js';
import { pdfImageDimensions,readPdfImageRawSamples } from '../image/pdfImageSamples.js';
import { resolvePdfImageColorSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { pdfImagePlacementMatrix } from '../content/pdfImagePlacement.js';

const MAX_PDF_REPLACEMENT_IMAGE_BYTES = 50 * 1024 * 1024;
const MAX_PDF_REPLACEMENT_IMAGE_PIXELS = 100_000_000;
const JPEG_SOF_MARKERS = new Set([
    0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7,
    0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf,
]);

type InputImage={dataBase64:string;mimeType:string;pageNumber:number};
export type AddImage=InputImage & {kind:'pdf.addImage';x:number;y:number;width:number;height?:number;rotation?:number};
export type ReplaceImage=InputImage & {kind:'pdf.replaceImage';imageName:string;resourceId:string};
export type ImageAddition={command:AddImage;imageName:string};
export type ImageWriter={
    nextRef():PdfRefValue;
    addObject(ref:PdfRefValue,value:PdfValue):void;
    resolveDictionary(value:PdfValue|undefined):PdfDictValue|null;
};
export type ContentWriter={
    model:PdfDocumentModel;
    entries:PdfDictValue['entries'];
    addContentStream(ref:PdfRefValue,ast:ReturnType<typeof createPdfAuthoredContentStreamAst>):void;
} & Pick<ImageWriter,'nextRef'|'addObject'>;

function decodeStrictBase64(value: string | undefined) {
    if (typeof value !== 'string' || value.length === 0) {
        throw new TypeError('PDF replacement image dataBase64 must not be empty');
    }
    if (value.length > Math.ceil(MAX_PDF_REPLACEMENT_IMAGE_BYTES / 3) * 4
        || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value)) {
        throw new TypeError('PDF replacement image dataBase64 must be canonical Base64');
    }
    const data = Buffer.from(value, 'base64');
    if (data.byteLength === 0 || data.byteLength > MAX_PDF_REPLACEMENT_IMAGE_BYTES) {
        throw new RangeError(`PDF replacement image must be at most ${MAX_PDF_REPLACEMENT_IMAGE_BYTES} bytes`);
    }
    return data;
}

export function jpegDimensions(data: Buffer) {
    if (data.byteLength < 4 || data[0] !== 0xff || data[1] !== 0xd8) {
        throw new TypeError('PDF replacement image must contain a JPEG file');
    }
    const readFrame = (markerOffset: number) => {
        const segmentLengthOffset = markerOffset + 2;
        if (segmentLengthOffset + 8 > data.byteLength) return null;
        const segmentLength = data.readUInt16BE(segmentLengthOffset);
        if (segmentLength < 8 || segmentLengthOffset + segmentLength > data.byteLength) return null;
        const precision = data[segmentLengthOffset + 2];
        const height = data.readUInt16BE(segmentLengthOffset + 3);
        const width = data.readUInt16BE(segmentLengthOffset + 5);
        const components = itemAt(data, segmentLengthOffset + 7);
        if (precision !== 8 || width < 1 || height < 1 || ![1, 3, 4].includes(components)) {
            throw new TypeError('PDF replacement JPEG must use 8-bit Gray, RGB, or CMYK samples');
        }
        if (width * height > MAX_PDF_REPLACEMENT_IMAGE_PIXELS) {
            throw new RangeError(`PDF replacement image must be at most ${MAX_PDF_REPLACEMENT_IMAGE_PIXELS} pixels`);
        }
        return { width, height, components };
    };
    let offset = 2;
    while (offset < data.byteLength) {
        while (offset < data.byteLength && data[offset] === 0xff) offset += 1;
        if (offset >= data.byteLength) break;
        const marker = itemAt(data, offset++);
        if (marker === 0xd9 || marker === 0xda) break;
        if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
        if (offset + 2 > data.byteLength) break;
        const segmentLength = data.readUInt16BE(offset);
        if (segmentLength < 2 || offset + segmentLength > data.byteLength) break;
        if (JPEG_SOF_MARKERS.has(marker)) {
            const frame = readFrame(offset - 2);
            if (frame) return frame;
            break;
        }
        offset += segmentLength;
    }
    // Some widely accepted JPEG encoders have emitted inconsistent ancillary
    // segment lengths. A bounded marker scan still recovers the authoritative
    // SOF dimensions while requiring a valid JPEG envelope.
    if (data[data.byteLength - 2] === 0xff && data[data.byteLength - 1] === 0xd9) {
        for (let index = 2; index + 10 < data.byteLength; index += 1) {
            if (data[index] !== 0xff || !JPEG_SOF_MARKERS.has(itemAt(data, index + 1))) continue;
            const frame = readFrame(index);
            if (frame) return frame;
        }
    }
    throw new TypeError('PDF replacement image does not contain a supported JPEG frame');
}

function resolvedDictionary(model: PdfDocumentModel, value: PdfValue | undefined) {
    const resolved = model.resolve(value);
    return isPdfDict(resolved) ? resolved : null;
}

export function pdfImageReplacementContext(model: PdfDocumentModel, page: PdfPageModel, command: ReplaceImage) {
    const parsed = parsePdfImageResourceId(command.resourceId);
    if (!parsed || parsed.objectNumber < 1) throw new TypeError('PDF image replacement requires an indirect image resource ID');
    if (parsed.pageNumber !== command.pageNumber) throw new Error('PDF image resource belongs to a different page');
    if (typeof command.imageName !== 'string' || command.imageName.length === 0
        || parsed.name !== sanitizePdfResourceToken(command.imageName)) {
        throw new Error('PDF image resource name does not match the requested image');
    }
    const xObjects = resolvedDictionary(model, page.resources.entries.XObject);
    if (!xObjects) throw new Error('PDF page does not have editable top-level image resources');
    const imageRef = xObjects.entries[command.imageName];
    const expectedRef = { kind: 'ref' as const, objectNumber: parsed.objectNumber, generationNumber: parsed.generationNumber };
    if (!samePdfRef(imageRef, expectedRef)) throw new Error('PDF image resource does not match the current page resource mapping');
    const currentImage = model.resolve(imageRef);
    if (!isPdfStream(currentImage) || !isPdfName(currentImage.dict.entries.Subtype) || currentImage.dict.entries.Subtype.value !== 'Image') {
        throw new Error('PDF image resource does not resolve to an Image XObject');
    }
    const image = pdfImportedImage(command);
    return { parsed, xObjects, imageRef, ...image };
}

export function pdfImportedImage(command: {dataBase64?:string; mimeType?:string}) {
    const data = decodeStrictBase64(command.dataBase64);
    return readPdfImportedImage(data, command.mimeType);
}

export function readPdfImportedImage(data: Buffer, mimeType: string | undefined) {
    if (mimeType === 'image/jpeg') return { kind: 'jpeg' as const, data, ...jpegDimensions(data) };
    if (mimeType === 'image/png') return { kind: 'png' as const, data, ...decodePdfImportedPng(data) };
    throw new TypeError('PDF image insertion and replacement require image/jpeg or image/png MIME type');
}

export function pdfAddedImagePlan(command: AddImage) {
    const intrinsic = pdfImportedImage(command);
    const x = finiteCoordinate(command.x, 'x');
    const y = finiteCoordinate(command.y, 'y');
    const width = positiveDimension(command.width, 'width');
    const height = command.height === undefined
        ? width * intrinsic.height / intrinsic.width
        : positiveDimension(command.height, 'height');
    if (!Number.isFinite(height) || height <= 0 || height > 10_000_000) {
        throw new RangeError('PDF inserted image height must be positive and at most 10000000');
    }
    const rotation=command.rotation ?? 0;
    if (!Number.isFinite(rotation)) throw new RangeError('PDF image angle must be a finite number');
    return Object.freeze({ x, y, width, height, rotation, intrinsic });
}

function pdfAddedImageOperations(command: AddImage, imageName: string) {
    const position = pdfAddedImagePlan(command);
    return [
        { operator: 'q', operands: [] },
        { operator: 'cm', operands: pdfImagePlacementMatrix(position) },
        { operator: 'Do', operands: [pdfName(imageName)] },
        { operator: 'Q', operands: [] },
    ];
}

export function applyPdfPageImageCommand({ command, page, nextRef, addObject, resolveDictionary, model, pendingValue }: ImageWriter & {
    command:AddImage|ReplaceImage;page: {resources:PdfDictValue;resourceOverride?:PdfDictValue};
    model:PdfDocumentModel;pendingValue(ref:PdfRefValue):PdfValue|undefined
}) {
    const currentXObjects = resolveDictionary(page.resources?.entries?.XObject);
    let imageName:string;
    let previous:PdfValue | undefined;
    if (command.kind === 'pdf.replaceImage') {
        imageName=command.imageName;
        const parsed = parsePdfImageResourceId(command.resourceId);
        const currentRef = currentXObjects?.entries?.[imageName];
        if (!parsed || !currentXObjects || !isPdfRef(currentRef)
            || currentRef.objectNumber !== parsed.objectNumber
            || currentRef.generationNumber !== parsed.generationNumber) {
            throw new Error('PDF image resource mapping changed before replacement');
        }
        previous=pendingValue(currentRef);
    }
    else {
        imageName = allocatePdfImageResourceName(currentXObjects?.entries ?? {});
    }
    const imageRef=addPdfImageObjects(pdfImportedImage(command),nextRef,addObject,previous,model);
    const resources = pdfDict({
        ...page.resources.entries,
        XObject: pdfDict({ ...(currentXObjects?.entries ?? {}), [imageName]: imageRef }),
    });
    page.resources = resources;
    page.resourceOverride = resources;
    return command.kind === 'pdf.addImage' ? Object.freeze({ command, imageName }) : null;
}

// A replacement changes image samples, not the geometry of the old mask.
// Color keys must be evaluated against the original samples. Copying a key
// into a different color space can expose pixels which were previously hidden.
type ImportedImage=ReturnType<typeof readPdfImportedImage>;
function retainedMask(source: PdfValue | undefined,model: PdfDocumentModel | undefined,image: ImportedImage){
    if(!isPdfStream(source))return {};
    if(!model)throw new Error('图片蒙版引用不可用。');
    const e=source.dict.entries;
    const embedded=model.resolve(e.SMaskInData);
    if(e.ImageMask===true || typeof embedded==='number' && embedded>0)throw new Error('无法安全替换模板或内嵌预乘蒙版图片。');
    const soft=model.resolve(e.SMask),hard=model.resolve(e.Mask);
    if(!soft && !hard){
        if(e.Mask || e.SMask)throw new Error('图片蒙版引用不可用。');
        return {};
    }
    if(soft && !isPdfStream(soft) || !soft && !isPdfStream(hard) && !isList(hard))
        throw new Error('无法解析图片蒙版。');
    const pixels=image.width*image.height;
    let alpha=image.kind==='png' && image.alpha?inflateSync(image.alpha,{maxOutputLength:pixels}):undefined;
    if(alpha && alpha.length!==pixels)throw new Error('替换图片的透明度通道不完整。');
    if(alpha?.every(value=>value===255))alpha=undefined;
    if(!alpha && isPdfStream(soft) && !soft.dict.entries.Matte)return {SMask:e.SMask};
    if(!alpha && !soft && isPdfStream(hard))return {Mask:e.Mask};
    const context=createPdfImageEncodingContext(model.objects,undefined,undefined);
    let opacity: ((x:number,y:number)=>number) | undefined;
    if(!soft && isList(hard)){
        const mask=context.resolveValues(e.Mask),dimensions=pdfImageDimensions(context,source);
        const space=resolvePdfImageColorSpace(context.colorContext,e.ColorSpace);
        const n=space && pdfColorComponentCount(space);
        if(!dimensions || !n || !isList(mask) || mask.length!==2*n || !mask.every((v): v is number => typeof v==='number' && Number.isSafeInteger(v)))
            throw new Error('颜色键蒙版与原图采样不一致。');
        const {width,height,bitsPerComponent}=dimensions;
        const size=Math.ceil(width*bitsPerComponent*n/8)*height;
        if(width*height>MAX_PDF_REPLACEMENT_IMAGE_PIXELS || size>256*1024*1024)
            throw new Error('颜色键蒙版超出处理范围。');
        const raw=context.decodeStream(source);
        if(raw.length!==size)throw new Error('颜色键蒙版缺少原图样本。');
        opacity=(x: number,y: number)=>pdfImageSamplesAreColorKeyed(readPdfImageRawSamples(raw,width,n,bitsPerComponent,
            Math.floor(x*width/image.width),Math.floor(y*height/image.height)),mask)?0:1;
    } else opacity=(pdfImageAlphaMask(context,source,image.width,image.height))?.opacityAt;
    if(!opacity)throw new Error('无法合成原图和新图的透明度。');
    const combined=alpha??Buffer.alloc(pixels,255);
    for(let i=0;i<pixels;i++)combined[i]=Math.round(itemAt(combined, i)*opacity(i%image.width,Math.floor(i/image.width)));
    return {alpha:compressPdfImageSamples(combined)};
}

export function addPdfImageObjects(image: ImportedImage, nextRef: () => import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue, addObject: (ref: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue | PdfStreamValue) => void, source?:PdfValue,model?:PdfDocumentModel) {
    const {alpha:combined,...mask}=retainedMask(source,model,image);
    const alpha=combined??(mask.SMask||mask.Mask||image.kind!=='png'?undefined:image.alpha);
    const softMaskRef = alpha ? nextRef() : undefined;
    if (softMaskRef && alpha) {
        addObject(softMaskRef, pdfStream(alpha, {
            Type: pdfName('XObject'), Subtype: pdfName('Image'),
            Width: image.width, Height: image.height,
            ColorSpace: pdfName('DeviceGray'), BitsPerComponent: 8,
            Filter: pdfName('FlateDecode'),
        }));
    }
    const imageRef = nextRef();
    const jpeg=image.kind==='jpeg';
    const space=jpeg?(image.components===1?'DeviceGray':image.components===4?'DeviceCMYK':'DeviceRGB'):image.colorSpace;
    addObject(imageRef, pdfStream(jpeg?image.data:image.samples, {
        Type: pdfName('XObject'), Subtype: pdfName('Image'),
        Width: image.width, Height: image.height,
        ColorSpace: pdfName(space), BitsPerComponent: 8,
        Filter: pdfName(jpeg?'DCTDecode':'FlateDecode'), ...(mask.Mask === undefined ? {} : { Mask: mask.Mask }),
        ...(mask.SMask === undefined ? {} : { SMask: mask.SMask }),
        ...(softMaskRef ? { SMask: softMaskRef } : {}),
    }));
    return imageRef;
}

export function appendPdfPageImageContent({ model, entries, additions, nextRef, addObject, addContentStream }: ContentWriter & {additions:ImageAddition[]}) {
    if (additions.length === 0) return;
    const contentRef = nextRef();
    addObject(contentRef, pdfStream(Buffer.alloc(0)));
    addContentStream(contentRef, createPdfAuthoredContentStreamAst(model, contentRef,
        additions.flatMap(({ command, imageName }) => pdfAddedImageOperations(command, imageName))));
    entries.Contents = appendPdfPageContent(model, entries.Contents, contentRef);
}

function finiteCoordinate(value: number, property: string) {
    if (!Number.isFinite(value) || Math.abs(value) > 10_000_000) {
        throw new TypeError(`PDF inserted image ${property} must be finite and within page-coordinate limits`);
    }
    return value;
}

function positiveDimension(value: number | undefined, property: string): number {
    if (value===undefined || !Number.isFinite(value) || value <= 0 || value > 10_000_000) {
        throw new RangeError(`PDF inserted image ${property} must be positive and at most 10000000`);
    }
    return value;
}

function allocatePdfImageResourceName(entries: Record<string, PdfValue>) {
    let index = 1;
    while (Object.hasOwn(entries, `MokrewImage${index}`)) index += 1;
    return `MokrewImage${index}`;
}
