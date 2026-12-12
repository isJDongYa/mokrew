// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfImageReplacement.mjs
import { parsePdfImageResourceId, sanitizePdfResourceToken } from '../document/pdfResourceIds.js';
import { createPdfAuthoredContentStreamAst } from '../document/pdfDocumentAst.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '../syntax/pdfValues.js';
import { appendPdfPageContent, pdfDict, pdfName, pdfStream, samePdfRef } from './pdfSessionMutationValues.js';
import { decodePdfImportedPng } from './pdfPngImport.js';
import { pdfImagePlacementMatrix } from '../content/pdfImagePlacement.js';

const MAX_PDF_REPLACEMENT_IMAGE_BYTES = 50 * 1024 * 1024;
const MAX_PDF_REPLACEMENT_IMAGE_PIXELS = 100_000_000;
const JPEG_SOF_MARKERS = new Set([
    0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7,
    0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf,
]);

function decodeStrictBase64(value) {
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

export function jpegDimensions(data) {
    if (data.byteLength < 4 || data[0] !== 0xff || data[1] !== 0xd8) {
        throw new TypeError('PDF replacement image must contain a JPEG file');
    }
    const readFrame = (markerOffset) => {
        const segmentLengthOffset = markerOffset + 2;
        if (segmentLengthOffset + 8 > data.byteLength) return null;
        const segmentLength = data.readUInt16BE(segmentLengthOffset);
        if (segmentLength < 8 || segmentLengthOffset + segmentLength > data.byteLength) return null;
        const precision = data[segmentLengthOffset + 2];
        const height = data.readUInt16BE(segmentLengthOffset + 3);
        const width = data.readUInt16BE(segmentLengthOffset + 5);
        const components = data[segmentLengthOffset + 7];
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
        const marker = data[offset++];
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
            if (data[index] !== 0xff || !JPEG_SOF_MARKERS.has(data[index + 1])) continue;
            const frame = readFrame(index);
            if (frame) return frame;
        }
    }
    throw new TypeError('PDF replacement image does not contain a supported JPEG frame');
}

function resolvedDictionary(model, value) {
    const resolved = model.resolve(value);
    return isPdfDict(resolved) ? resolved : null;
}

export function pdfImageReplacementContext(model, page, command) {
    const parsed = parsePdfImageResourceId(command.resourceId);
    if (!parsed || parsed.objectNumber < 1) throw new TypeError('PDF image replacement requires an indirect image resource ID');
    if (parsed.pageNumber !== command.pageNumber) throw new Error('PDF image resource belongs to a different page');
    if (typeof command.imageName !== 'string' || command.imageName.length === 0
        || parsed.name !== sanitizePdfResourceToken(command.imageName)) {
        throw new Error('PDF image resource name does not match the requested image');
    }
    const xObjects = resolvedDictionary(model, page.resources?.entries?.XObject);
    if (!xObjects) throw new Error('PDF page does not have editable top-level image resources');
    const imageRef = xObjects.entries[command.imageName];
    const expectedRef = { kind: 'ref', objectNumber: parsed.objectNumber, generationNumber: parsed.generationNumber };
    if (!samePdfRef(imageRef, expectedRef)) throw new Error('PDF image resource does not match the current page resource mapping');
    const currentImage = model.resolve(imageRef);
    if (!isPdfStream(currentImage) || !isPdfName(currentImage.dict.entries.Subtype) || currentImage.dict.entries.Subtype.value !== 'Image') {
        throw new Error('PDF image resource does not resolve to an Image XObject');
    }
    const image = pdfImportedImage(command);
    return { parsed, xObjects, imageRef, ...image };
}

export function pdfImportedImage(command) {
    const data = decodeStrictBase64(command.dataBase64);
    return readPdfImportedImage(data, command.mimeType);
}

export function readPdfImportedImage(data, mimeType) {
    if (mimeType === 'image/jpeg') return { kind: 'jpeg', data, ...jpegDimensions(data) };
    if (mimeType === 'image/png') return { kind: 'png', data, ...decodePdfImportedPng(data) };
    throw new TypeError('PDF image insertion and replacement require image/jpeg or image/png MIME type');
}

export function pdfAddedImagePlan(command) {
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

function pdfAddedImageOperations(command, imageName) {
    const position = pdfAddedImagePlan(command);
    return [
        { operator: 'q', operands: [] },
        { operator: 'cm', operands: pdfImagePlacementMatrix(position) },
        { operator: 'Do', operands: [pdfName(imageName)] },
        { operator: 'Q', operands: [] },
    ];
}

export function applyPdfPageImageCommand({ command, page, nextRef, addObject, resolveDictionary }) {
    const currentXObjects = resolveDictionary(page.resources?.entries?.XObject);
    let imageName = command.imageName;
    if (command.kind === 'pdf.replaceImage') {
        const parsed = parsePdfImageResourceId(command.resourceId);
        const currentRef = currentXObjects?.entries?.[imageName];
        if (!parsed || !currentXObjects || !isPdfRef(currentRef)
            || currentRef.objectNumber !== parsed.objectNumber
            || currentRef.generationNumber !== parsed.generationNumber) {
            throw new Error('PDF image resource mapping changed before replacement');
        }
    }
    else {
        imageName = allocatePdfImageResourceName(currentXObjects?.entries ?? {});
    }
    const imageRef = addPdfImportedImageObjects(command, nextRef, addObject);
    const resources = pdfDict({
        ...page.resources.entries,
        XObject: pdfDict({ ...(currentXObjects?.entries ?? {}), [imageName]: imageRef }),
    });
    page.resources = resources;
    page.resourceOverride = resources;
    return command.kind === 'pdf.addImage' ? Object.freeze({ command, imageName }) : null;
}

function addPdfImportedImageObjects(command, nextRef, addObject) {
    return addPdfImageObjects(pdfImportedImage(command), nextRef, addObject);
}

export function addPdfImageObjects(image, nextRef, addObject) {
    if (image.kind === 'jpeg') {
        const imageRef = nextRef();
        addObject(imageRef, pdfStream(image.data, {
            Type: pdfName('XObject'),
            Subtype: pdfName('Image'),
            Width: image.width,
            Height: image.height,
            ColorSpace: pdfName(image.components === 1 ? 'DeviceGray' : image.components === 4 ? 'DeviceCMYK' : 'DeviceRGB'),
            BitsPerComponent: 8,
            Filter: pdfName('DCTDecode'),
        }));
        return imageRef;
    }
    const softMaskRef = image.alpha ? nextRef() : undefined;
    if (softMaskRef) {
        addObject(softMaskRef, pdfStream(image.alpha, {
            Type: pdfName('XObject'), Subtype: pdfName('Image'),
            Width: image.width, Height: image.height,
            ColorSpace: pdfName('DeviceGray'), BitsPerComponent: 8,
            Filter: pdfName('FlateDecode'),
        }));
    }
    const imageRef = nextRef();
    addObject(imageRef, pdfStream(image.samples, {
        Type: pdfName('XObject'), Subtype: pdfName('Image'),
        Width: image.width, Height: image.height,
        ColorSpace: pdfName(image.colorSpace), BitsPerComponent: 8,
        Filter: pdfName('FlateDecode'),
        ...(softMaskRef ? { SMask: softMaskRef } : {}),
    }));
    return imageRef;
}

export function appendPdfPageImageContent({ model, entries, additions, nextRef, addObject, addContentStream }) {
    if (additions.length === 0) return;
    const contentRef = nextRef();
    addObject(contentRef, pdfStream(Buffer.alloc(0)));
    addContentStream(contentRef, createPdfAuthoredContentStreamAst(model, contentRef,
        additions.flatMap(({ command, imageName }) => pdfAddedImageOperations(command, imageName))));
    entries.Contents = appendPdfPageContent(model, entries.Contents, contentRef);
}

function finiteCoordinate(value, property) {
    if (!Number.isFinite(value) || Math.abs(value) > 10_000_000) {
        throw new TypeError(`PDF inserted image ${property} must be finite and within page-coordinate limits`);
    }
    return value;
}

function positiveDimension(value, property) {
    if (!Number.isFinite(value) || value <= 0 || value > 10_000_000) {
        throw new RangeError(`PDF inserted image ${property} must be positive and at most 10000000`);
    }
    return value;
}

function allocatePdfImageResourceName(entries) {
    let index = 1;
    while (Object.hasOwn(entries, `MokrewImage${index}`)) index += 1;
    return `MokrewImage${index}`;
}
