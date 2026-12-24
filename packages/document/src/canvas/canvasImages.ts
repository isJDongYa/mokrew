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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfCanvasImage, PdfPaintContext, PdfImage, PdfCanvasRuntime } from './canvasSurface.js';
import type { PdfRenderOp } from './renderTypes.js';
import { clampPdfAlpha, PdfCanvasRenderError } from './canvasBasics.js';
export const decodeBase64Bytes = (value: string) => {
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
    const clean = String(value).replace(/\s/gu, '').replace(/=+$/u, '');
    const bytes = new Uint8Array(Math.floor(clean.length * 6 / 8));
    let buffer = 0;
    let bits = 0;
    let output = 0;
    for (const character of clean) {
        const digit = alphabet.indexOf(character);
        if (digit < 0)
            throw new TypeError('PDF image data contains invalid Base64');
        buffer = (buffer << 6) | digit;
        bits += 6;
        if (bits >= 8) {
            bits -= 8;
            bytes[output++] = (buffer >> bits) & 0xff;
        }
    }
    return output === bytes.length ? bytes : bytes.subarray(0, output);
};
export const createPdfImageDataCanvas = (width: number, height: number, rgba: Uint8Array | Uint8ClampedArray, browserRuntime: PdfCanvasRuntime | undefined) => {
    if (!browserRuntime?.document) {
        throw new PdfCanvasRenderError('pdf-render-canvas.image-surface-unavailable', 'PDF image rendering requires a document canvas surface.');
    }
    const imageCanvas = browserRuntime.document.createElement('canvas');
    imageCanvas.width = width;
    imageCanvas.height = height;
    const imageContext = imageCanvas.getContext('2d');
    if (!imageContext) {
        throw new PdfCanvasRenderError('pdf-render-canvas.image-surface-unavailable', 'PDF image rendering requires a 2D image canvas surface.');
    }
    const imageData = imageContext.createImageData(width, height);
    imageData.data.set(rgba.subarray(0, imageData.data.length));
    imageContext.putImageData(imageData, 0, 0);
    return imageCanvas;
};
export const drawPdfImageUnitSquare = (context: PdfPaintContext, image: PdfCanvasImage, interpolate: boolean, alpha?: number) => {
    const previousSmoothing = context.imageSmoothingEnabled;
    const previousAlpha = context.globalAlpha;
    context.save();
    context.imageSmoothingEnabled = interpolate;
    if (typeof alpha === 'number') {
        context.globalAlpha = clampPdfAlpha(alpha);
    }
    context.scale(1, -1);
    context.drawImage(image, 0, -1, 1, 1);
    context.restore();
    context.imageSmoothingEnabled = previousSmoothing;
    if (typeof alpha === 'number') {
        context.globalAlpha = previousAlpha;
    }
};
export const loadPdfImageResource = (imageUrl: string, signal: AbortSignal | undefined, browserRuntime?: PdfCanvasRuntime) => {
    const ImageConstructor = browserRuntime?.window?.Image;
    const DomException = browserRuntime?.window?.DOMException ?? Error;
    if (!ImageConstructor) {
        return Promise.reject(new PdfCanvasRenderError('pdf-render-canvas.image-resource-unavailable', 'PDF image rendering requires browser image resources.'));
    }
    if (!imageUrl) {
        return Promise.reject(new PdfCanvasRenderError('pdf-render-canvas.image-resource-missing', 'PDF image rendering requires an image resource URL.'));
    }
    return new Promise<PdfImage>((resolve, reject) => {
        const image = new ImageConstructor();
        image.onload = () => {
            if (signal?.aborted) {
                reject(new DomException('PDF image loading was aborted.', 'AbortError'));
                return;
            }
            resolve(image);
        };
        image.onerror = () => {
            reject(new PdfCanvasRenderError('pdf-render-canvas.image-resource-invalid', 'PDF image resource could not be decoded.'));
        };
        if (signal?.aborted) {
            reject(new DomException('PDF image loading was aborted.', 'AbortError'));
            return;
        }
        image.src = imageUrl;
    });
};
export const drawRgbaImageData = (context: PdfPaintContext, image: {
    width: number;
    height: number;
    interpolate: boolean;
    rgba: string;
  }, alpha: number | undefined, browserRuntime: PdfCanvasRuntime | undefined) => {
    if (image.width <= 0 || image.height <= 0) {
        return;
    }
    if (typeof image.rgba !== 'string' || image.rgba.length === 0) {
        throw new PdfCanvasRenderError('pdf-render-canvas.image-rgba-missing', 'PDF image rendering requires decoded RGBA pixels in the render operation.');
    }
    const bytes = decodeBase64Bytes(image.rgba);
    if (bytes.length < image.width * image.height * 4) {
        throw new PdfCanvasRenderError('pdf-render-canvas.image-rgba-missing', 'PDF image rendering requires decoded RGBA pixels in the render operation.');
    }
    drawPdfImageUnitSquare(context, createPdfImageDataCanvas(image.width, image.height, bytes, browserRuntime), image.interpolate, alpha);
};
export const drawImageMaskData = (context: PdfPaintContext, command: Extract<PdfRenderOp, { type: 'drawImageMask' }>, alpha: number | undefined, browserRuntime: PdfCanvasRuntime | undefined) => {
    if (command.width <= 0 || command.height <= 0) {
        return;
    }
    const bytes = decodeBase64Bytes(command.data);
    const byteValue = (channel: number) => Math.max(0, Math.min(255, Math.round(channel * 255)));
    const red = byteValue(command.color[0]), green = byteValue(command.color[1]), blue = byteValue(command.color[2]);
    const rgba = new Uint8ClampedArray(command.width * command.height * 4);
    const rowBytes = Math.ceil(command.width / 8);
    for (let pixelIndex = 0; pixelIndex < command.width * command.height; pixelIndex += 1) {
        const column = pixelIndex % command.width;
        const row = Math.floor(pixelIndex / command.width);
        const byte = bytes[row * rowBytes + Math.floor(column / 8)] ?? 0;
        const bit = (byte >> (7 - (column % 8))) & 1;
        const outputOffset = pixelIndex * 4;
        rgba[outputOffset] = red;
        rgba[outputOffset + 1] = green;
        rgba[outputOffset + 2] = blue;
        rgba[outputOffset + 3] = bit === command.opaqueBit ? 255 : 0;
    }
    const stencil=createPdfImageDataCanvas(command.width,command.height,rgba,browserRuntime);
    const mask=command.softMask;
    if (!mask) {
        drawPdfImageUnitSquare(context,stencil,command.interpolate,alpha);
        return;
    }
    const source=decodeBase64Bytes(mask.alpha);
    const grayRgba=new Uint8ClampedArray(mask.width*mask.height*4);
    for (let pixel=0;pixel<source.length;pixel++) grayRgba[pixel*4+3]=itemAt(source, pixel);
    const softMask=createPdfImageDataCanvas(mask.width,mask.height,grayRgba,browserRuntime);
    const matrix=context.getTransform();
    const width=Math.min(16_384,Math.max(command.width,mask.width,Math.ceil(Math.hypot(matrix.a,matrix.b))));
    const height=Math.min(16_384,Math.max(command.height,mask.height,Math.ceil(Math.hypot(matrix.c,matrix.d))));
    const scale=Math.min(1,Math.sqrt(16_777_216/(width*height)));
    if (!browserRuntime) throw new PdfCanvasRenderError('pdf-render-canvas.image-surface-unavailable','PDF masks require a canvas surface.');
    const combined=browserRuntime.document.createElement('canvas');
    combined.width=Math.max(1,Math.floor(width*scale));
    combined.height=Math.max(1,Math.min(Math.floor(height*scale),Math.floor(16_777_216/combined.width)));
    const target=combined.getContext('2d');
    if (!target) throw new PdfCanvasRenderError('pdf-render-canvas.image-surface-unavailable','PDF stencil masks require a 2D image canvas surface.');
    target.imageSmoothingEnabled=command.interpolate;
    target.drawImage(stencil,0,0,combined.width,combined.height);
    target.globalCompositeOperation='destination-in';
    target.imageSmoothingEnabled=mask.interpolate;
    target.drawImage(softMask,0,0,combined.width,combined.height);
    drawPdfImageUnitSquare(context,combined,false,alpha);
};
