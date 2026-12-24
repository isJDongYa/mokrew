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
import { isObject } from '@mokrew/contracts/field-values';
import { findBackground, pictureCorrection, sharpenPicture } from '@mokrew/document/drawing/picture-effects';
import { stampPicture } from '@mokrew/pptx-shared/pptx-picture-effects';
import type { Image, SKRSContext2D } from '@napi-rs/canvas';
import { PPTX_PICTURE_MAXIMUM_AXIS } from '../ast/pictureBatch.js';
import { decodePptxStaticPicture, pptxPictureCanvas } from './pictureRaster.js';

type Settings = Readonly<Record<string, unknown>>;

function companion(input: Settings) {
  if (input.image === undefined) return;
  if (!isObject(input.image)) throw new TypeError('Invalid overlay image');
  const { mime, dataBase64 } = input.image;
  if (typeof dataBase64 !== 'string' || !dataBase64.length || dataBase64.length > 16 * 1024 * 1024
    || !/^[A-Za-z0-9+/]+={0,2}$/u.test(dataBase64) || typeof mime !== 'string') throw new TypeError('Invalid overlay image');
  return decodePptxStaticPicture(Buffer.from(dataBase64, 'base64'), mime);
}

function colour(value: unknown): string {
  if (typeof value !== 'string' || !/^#[0-9a-f]{6}$/iu.test(value)) throw new TypeError('Expected a six-digit RGB colour');
  return value;
}

function rewriteSettings(input: Settings) {
  const { mode } = input;
  if (mode === 'sharpen') return { mode, amount: finite(input.amount, 1, 200, 'sharpness') } as const;
  if (mode === 'background') return { mode, tolerance: finite(input.tolerance, 1, 100, 'background tolerance'),
    color: input.color === undefined ? undefined : colour(input.color), image: companion(input) } as const;
  if (mode === 'turn') {
    const turn = input.turn;
    if (turn !== 'left' && turn !== 'right' && turn !== 'horizontal' && turn !== 'vertical') {
      throw new RangeError('Choose a rotation or reflection');
    }
    return { mode, turn } as const;
  }
  if (mode === 'crop') {
    const width = finite(input.width, 1, PPTX_PICTURE_MAXIMUM_AXIS, 'crop width');
    const height = finite(input.height, 1, PPTX_PICTURE_MAXIMUM_AXIS, 'crop height');
    if (!Number.isInteger(width) || !Number.isInteger(height)) throw new RangeError('Crop dimensions must be integers');
    return { mode, width, height, ratio: input.ratio === true, x: finite(input.x ?? 50, 0, 100, 'crop x'),
      y: finite(input.y ?? 50, 0, 100, 'crop y'), radius: finite(input.radius ?? 0, 0, PPTX_PICTURE_MAXIMUM_AXIS / 2, 'corner radius') } as const;
  }
  if (mode === 'resize') {
    if (input.percent !== undefined) {
      if (input.width !== undefined || input.height !== undefined || input.lock !== undefined) {
        throw new TypeError('Select either relative scale or target dimensions');
      }
      return { mode: 'scale', factor: finite(input.percent, 1, 1000, 'picture scale') / 100 } as const;
    }
    const width = finite(input.width, 1, PPTX_PICTURE_MAXIMUM_AXIS, 'width');
    const height = finite(input.height, 1, PPTX_PICTURE_MAXIMUM_AXIS, 'height');
    if (!Number.isInteger(width) || !Number.isInteger(height)) throw new RangeError('Picture dimensions must be integers');
    return { mode, width, height, lock: input.lock !== false } as const;
  }
  if (mode === 'stamp') {
    const image = companion(input);
    const font = validText(input.font ?? 'Arial', 80, 'font');
    if (/["\\]/u.test(font)) throw new TypeError('Invalid picture font');
    return { mode, image, stamp: {
      text: image ? '' : validText(input.text, 160, 'picture text'), font, color: colour(input.color ?? '#ffffff'),
      x: finite(input.x, 0, 100, 'x'), y: finite(input.y, 0, 100, 'y'),
      size: finite(input.size, 1, 100, 'size'), angle: finite(input.angle, -360, 360, 'angle'),
      opacity: finite(input.opacity, 1, 100, 'opacity'), gap: finite(input.gap, 0, 200, 'gap'), tile: input.tile === true,
    } } as const;
  }
  if (mode === 'deskew') {
    if (input.automatic === true) return { mode, degrees: undefined } as const;
    const degrees = finite(input.degrees, -20, 20, 'tilt correction');
    if (degrees === 0) throw new RangeError('Enter a nonzero tilt correction');
    return { mode, degrees } as const;
  }
  if (mode === 'watermark') {
    return { mode, text: validText(input.text, 100, 'watermark'), opacity: finite(input.opacity, 10, 100, 'watermark opacity') } as const;
  }
  if (mode !== 'compress') throw new TypeError('Unsupported picture adjustment');
  const maxDimension = finite(input.maxDimension, 64, PPTX_PICTURE_MAXIMUM_AXIS, 'maximum picture dimension');
  if (!Number.isInteger(maxDimension)) throw new TypeError('Maximum picture dimension must be an integer');
  return { mode, maxDimension, quality: finite(input.quality, 10, 100, 'JPEG quality') } as const;
}

export function pictureRewrite(input: Settings) {
  const settings = rewriteSettings(input);
  return (image: Image) => rewritePicture(image, settings);
}

function rewritePicture(image: Image, settings: ReturnType<typeof rewriteSettings>) {
  const { width, height } = image;
  if (settings.mode === 'turn') {
    const swap = settings.turn === 'left' || settings.turn === 'right';
    const surface = pptxPictureCanvas(swap ? height : width, swap ? width : height);
    surface.translate(surface.canvas.width / 2, surface.canvas.height / 2);
    if (swap) surface.rotate(settings.turn === 'right' ? Math.PI / 2 : -Math.PI / 2);
    else surface.scale(settings.turn === 'horizontal' ? -1 : 1, settings.turn === 'vertical' ? -1 : 1);
    surface.drawImage(image, -width / 2, -height / 2);
    return { surface, unchanged: false };
  }
  if (settings.mode === 'crop') {
    const factor = Math.min(width / settings.width, height / settings.height);
    const w = Math.max(1, Math.round(settings.width * factor)), h = Math.max(1, Math.round(settings.height * factor));
    const surface = pptxPictureCanvas(settings.ratio ? w : settings.width, settings.ratio ? h : settings.height);
    const { width: outW, height: outH } = surface.canvas;
    if (settings.radius > Math.min(outW, outH) / 2) throw new RangeError('Reduce the corner radius');
    if (settings.radius > 0) {
      surface.beginPath();
      surface.roundRect(0, 0, outW, outH, settings.radius);
      surface.clip();
    }
    surface.imageSmoothingQuality = 'high';
    surface.drawImage(image, Math.round((width - w) * settings.x / 100), Math.round((height - h) * settings.y / 100),
      w, h, 0, 0, outW, outH);
    return { surface, unchanged: false };
  }
  const scale = settings.mode === 'compress' ? Math.min(1, settings.maxDimension / Math.max(width, height))
    : settings.mode === 'scale' ? settings.factor
    : settings.mode === 'resize' ? Math.min(settings.width / width, settings.height / height) : 1;
  if (Math.round(Math.max(width, height) * scale) > PPTX_PICTURE_MAXIMUM_AXIS) {
    throw new RangeError('Picture dimensions must not exceed 4096 pixels');
  }
  const canvas = settings.mode === 'resize' && !settings.lock ? pptxPictureCanvas(settings.width, settings.height)
    : pptxPictureCanvas(Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale)));
  if (settings.mode !== 'deskew') {
    canvas.imageSmoothingQuality = 'high';
    canvas.drawImage(image, 0, 0, canvas.canvas.width, canvas.canvas.height);
    if (settings.mode === 'watermark') paintWatermark(canvas, width, height, settings.text, settings.opacity / 100);
    if (settings.mode === 'stamp') stampPicture(canvas, width, height, settings.stamp, settings.image);
    if (settings.mode === 'sharpen' || settings.mode === 'background') {
      const pixels = canvas.getImageData(0, 0, width, height);
      if (settings.mode === 'sharpen') sharpenPicture(pixels, settings.amount);
      else {
        const result = findBackground(pixels, settings.tolerance);
        if (!result.remaining) throw new Error('No foreground found. Reduce the tolerance.');
        for (const [i, state] of result.mask.entries()) if (state === 1) pixels.data[i*4+3] = 0;
      }
      canvas.putImageData(pixels, 0, 0);
      if (settings.mode === 'background') {
        canvas.globalCompositeOperation = 'destination-over';
        const bg = settings.image;
        if (bg) {
          const fit = Math.max(width / bg.width, height / bg.height);
          canvas.drawImage(bg, (width-bg.width*fit)/2, (height-bg.height*fit)/2, bg.width*fit, bg.height*fit);
        } else if (settings.color) {
          canvas.fillStyle = settings.color;
          canvas.fillRect(0, 0, width, height);
        }
      }
    }
    return { surface: canvas, unchanged: false };
  }
  let correction = settings.degrees;
  if (correction === undefined) {
    const ratio = Math.min(1, 768 / Math.max(width, height));
    const w = Math.max(1, Math.round(width * ratio)), h = Math.max(1, Math.round(height * ratio));
    const sample = pptxPictureCanvas(w, h);
    sample.drawImage(image, 0, 0, w, h);
    correction = pictureCorrection(sample.getImageData(0, 0, w, h));
  }
  const angle = correction * Math.PI / 180;
  const projectedWidth = width * Math.cos(angle) + height * Math.abs(Math.sin(angle));
  const projectedHeight = height * Math.cos(angle) + width * Math.abs(Math.sin(angle));
  const fit = Math.min(width / projectedWidth, height / projectedHeight);
  canvas.translate(width / 2, height / 2);
  canvas.rotate(angle);
  canvas.scale(fit, fit);
  canvas.drawImage(image, -width / 2, -height / 2);
  return { surface: canvas, unchanged: correction === 0, correction };
}

function paintWatermark(context: SKRSContext2D, width: number, height: number, text: string, opacity: number) {
  const size = Math.max(6, Math.round(Math.min(width, height) * .10));
  const padding = Math.max(2, Math.round(size * .46));
  const margin = Math.max(1, Math.round(Math.min(width, height) * .045));
  const available = Math.max(1, width - 2 * margin - 2 * padding);
  context.font = `bold ${size}px sans-serif`;
  context.textBaseline = 'middle';
  const measured = Math.min(context.measureText(text).width, available);
  const start = width - margin - measured - 2 * padding;
  const top = height - margin - size - 2 * padding;
  context.globalAlpha = opacity;
  context.fillStyle = '#14252d';
  context.fillRect(start, top, measured + 2 * padding, size + 2 * padding);
  context.fillStyle = '#ffffff';
  context.fillText(text, start + padding, top + padding + size * .5, available);
}

export function validText(value: unknown, limit: number, field: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > limit || /[\x00-\x1f]/u.test(value)) {
    throw new TypeError('Invalid PPTX ' + field);
  }
  return value.trim();
}

export function finite(value: unknown, min: number, max: number, field: string) {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max) throw new RangeError('Invalid PPTX ' + field);
  return value;
}
