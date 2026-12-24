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
import { isBox, isMatrix, isPair } from '@mokrew/contracts/pdf-values';
import { optionalField, numbers as numericComponents, isList } from '@mokrew/contracts/field-values';
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { readEditedPdfContentStreams } from '../document/pdfDocumentContentAst.js';
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { evaluatePdfFunctionValue } from '../functions/pdfFunctions.js';
import { isPdfDict, isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

export const processColorants = ['Cyan', 'Magenta', 'Yellow', 'Black'] as const;
export type ProcessColorant = typeof processColorants[number];
type Ink = [number, number, number, number];
type RGB = [number, number, number];
type Point = [number, number];
type AxisMatrix = [number, number, number, number];
type ContentStream = Parameters<typeof decodePdfEmbeddedStreamData>[1];
type Screen = { frequency: number; angle: number };
type Rectangle = { x: number; y: number; width: number; height: number; ink: Ink; state?: string; origin: Point };
type Curve = (input: number) => number;
type Graphics = { fill: Ink | RGB; state?: string; origin: Point; matrix: AxisMatrix; black?: Curve; undercolor?: Curve };
type ScreenState = Screen & { named: boolean };
type StateParameters = { screen?: ScreenState; origin?: Point; black?: Curve; undercolor?: Curve };
const supportedStateKeys = new Set(['Type', 'HT', 'HTO', 'BG', 'BG2', 'UCR', 'UCR2']);
const dpi = 288;
const pixelsPerPoint = dpi / 72;

function unsupported(): never {
  throw new Error('此页超出了过程色色版预览范围。支持直接设备色的矩形填充和 Type 5 中的 Type 1 圆形网屏。');
}

export function processColorant(value: unknown): ProcessColorant {
  const colorant = processColorants.find(name => name === value);
  if (!colorant) throw new RangeError('请选择青、品红、黄或黑色版。');
  return colorant;
}

export function processPlateGraphicsState(model: PdfDocumentModel, pageNumber: number, resource: string) {
  const page = model.getPages()[pageNumber - 1];
  if (!page || !Number.isSafeInteger(pageNumber)) throw new RangeError('请选择有效的 PDF 页码。');
  const resources = page.resources;
  const states = model.resolve(resources?.entries.ExtGState);
  const state = isPdfDict(states) && model.resolve(states.entries[resource]);
  if (!isPdfDict(resources) || !isPdfDict(states) || !isPdfDict(state)) unsupported();
  return { page, resources, states, state };
}

export function processScreenResources(model: PdfDocumentModel, pageNumber: number, resource: string) {
  const { page, resources, states, state } = processPlateGraphicsState(model, pageNumber, resource);
  const halftone = model.resolve(state.entries.HT);
  if (!isPdfDict(halftone) || model.resolve(halftone.entries.HalftoneType) !== 5) unsupported();
  return { page, resources, states, state, halftone };
}

function supportedCoordinate(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && Math.abs(value) <= 1e6;
}

export function processPlateOrigin(model: PdfDocumentModel, value: unknown): Point {
  const items = model.resolve(value);
  const point: unknown[] = isList(items) ? items.map(item => model.resolve(item)) : [];
  if (effectivePdfVersion(model) !== '2.0' || !isPair(point) || !point.every(supportedCoordinate)) unsupported();
  return [point[0], point[1]];
}

function legacyCurve(model: PdfDocumentModel, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, minimum: number, replacement: boolean): Curve {
  const input = model.resolve(value);
  const version = Number(effectivePdfVersion(model));
  if (replacement && version < 1.3) unsupported();
  if (replacement && isPdfName(input) && input.value === 'Default') return ink => ink;
  const dict = isPdfStream(input) ? input.dict : input;
  const type = isPdfDict(dict) && model.resolve(dict.entries.FunctionType);
  if (version < 1.2 || type !== 0 && !(type === 2 && version >= 1.3)) unsupported();
  if (isPdfStream(input) && (input.dict.entries.F != null || input.data.length > 65536)) unsupported();
  const context = {
    resolveValue: (item: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined) => model.resolve(item),
    decodeStream: (stream: ContentStream) => decodePdfEmbeddedStreamData(model.objects, stream,
      { limits: { maxDecodedBytes: 65536 } }),
  };
  return ink => {
    const result = evaluatePdfFunctionValue(context, value, [ink]);
    if (result?.length !== 1 || result[0]===undefined || !Number.isFinite(result[0])) unsupported();
    return Math.max(minimum, Math.min(1, result[0]));
  };
}

function plateInk({ fill, black, undercolor }: Graphics): Ink {
  if (fill.length === 4) return fill;
  const [red, green, blue] = fill;
  const c = 1 - red;
  const m = 1 - green;
  const y = 1 - blue;
  const k = Math.min(c, m, y);
  const removed = undercolor?.(k) ?? k;
  const clip = (value: number) => Math.min(1, Math.max(0, value));
  return [clip(c - removed), clip(m - removed), clip(y - removed), black?.(k) ?? k];
}

export function roundProcessScreen(model: PdfDocumentModel, value: unknown): Screen {
  const candidate = model.resolve(value);
  if (!isPdfDict(candidate)) unsupported();
  const read = (key: string) => model.resolve(candidate.entries[key]);
  const frequency = read('Frequency');
  const angle = read('Angle');
  const transfer = read('TransferFunction');
  const spot = read('SpotFunction');
  if (read('HalftoneType') !== 1 || !isPdfName(spot) || spot.value !== 'Round'
    || typeof angle!=='number' || !Number.isFinite(angle) || Math.abs(angle) > 360
    || typeof frequency!=='number' || !Number.isFinite(frequency) || (frequency) < 1 || (frequency) > dpi / 4
    || (transfer != null && !(isPdfName(transfer) && transfer.value === 'Identity'))) unsupported();
  return { frequency: frequency, angle: angle };
}

function processScreenState(model: PdfDocumentModel, pageNumber: number, resource: string, channel: ProcessColorant): StateParameters {
  const { state } = processPlateGraphicsState(model, pageNumber, resource);
  const { HT, HTO, BG, BG2, UCR, UCR2 } = state.entries;
  if (Object.keys(state.entries).some(key => !supportedStateKeys.has(key))) unsupported();
  const result: StateParameters = {};
  if (HT !== undefined) {
    const { halftone } = processScreenResources(model, pageNumber, resource);
    const fallback = roundProcessScreen(model, halftone.entries.Default);
    const named = halftone.entries[channel] != null;
    result.screen = { ...(named ? roundProcessScreen(model, halftone.entries[channel]) : fallback), named };
  }
  if (HTO !== undefined) result.origin = processPlateOrigin(model, HTO);
  if (BG2 != null || BG != null) result.black = legacyCurve(model, BG2 ?? BG, 0, BG2 != null);
  if (UCR2 != null || UCR != null) result.undercolor = legacyCurve(model, UCR2 ?? UCR, -1, UCR2 != null);
  return result;
}

function readPlate(model: PdfDocumentModel, pageNumber: number, channel: ProcessColorant, signal?: AbortSignal) {
  const page = model.getPages()[pageNumber - 1];
  if (!page || !Number.isSafeInteger(pageNumber)) throw new RangeError('请选择有效的 PDF 页码。');
  const [left,bottom,right,top] = pdfBoxCoordinates(page.cropBox);
  const { contents, dict, resources } = page;
  const width = Math.ceil((right - left) * pixelsPerPoint);
  const height = Math.ceil((top - bottom) * pixelsPerPoint);
  const spaces = model.resolve(resources?.entries.ColorSpace);
  if (page.rotation || (dict.entries.UserUnit != null && model.resolve(dict.entries.UserUnit) !== 1)
    || !Number.isFinite(width) || !Number.isFinite(height) || width < 1 || height < 1 || width > 4096 || height > 4096
    || dict.entries.Group != null || dict.entries.Annots != null
    || isPdfDict(spaces) && ['DefaultCMYK', 'DefaultGray', 'DefaultRGB'].some(key => spaces.entries[key] != null)
    || contents.length > 16 || contents.some((stream: ContentStream) => stream.dict.entries.F != null || stream.data.length > 1024 * 1024)) unsupported();

  const rectangles: Rectangle[] = [];
  const screenStates = new Map<string, ScreenState>();
  const parameters = new Map<string, StateParameters>();
  const stack: Graphics[] = [];
  let current: Graphics = { fill: [0, 0, 0, 1], matrix: [1, 1, 0, 0], origin: [0, 0] };
  let rect: [number, number, number, number] | undefined;
  const editedStreams = new Map([...readEditedPdfContentStreams(model)].map(([key, ast]) => [model.objects.get(key)?.value, ast]));
  for (const stream of contents) {
    signal?.throwIfAborted();
    const ast = editedStreams.get(stream) ?? parsePdfContentStreamAst(
      decodePdfEmbeddedStreamData(model.objects, stream, { limits: { maxDecodedBytes: 1024 * 1024 } }),
    );
    if (ast.trailingOperandCount || ast.nodes.length > 4096) unsupported();
    for (const { operator, operands, operandError } of ast.nodes) {
      if (operandError) unsupported();
      const numbers = operands;
      switch (operator) {
        case 'q':
          if (stack.length >= 64) unsupported();
          stack.push({ ...current });
          break;
        case 'Q':
          current = stack.pop() ?? unsupported();
          break;
        case 'cm': {
          if (!isMatrix(numbers)) unsupported();
          const [a, b, c, d, x, y] = numbers;
          if (rect || b !== 0 || c !== 0 || !a || !d || !numbers.every(supportedCoordinate)) unsupported();
          const [sx, sy, tx, ty] = current.matrix;
          current.matrix = [sx * a, sy * d, tx + sx * x, ty + sy * y];
          if (!current.matrix.every(supportedCoordinate)) unsupported();
          break;
        }
        case 'gs': {
          const name = operands[0];
          if (!isPdfName(name)) unsupported();
          const resource = name.value;
          let state = parameters.get(resource);
          if (!state) {
            state = processScreenState(model, pageNumber, resource, channel);
            parameters.set(resource, state);
          }
          if (state.screen) {
            screenStates.set(resource, state.screen);
            current.state = resource;
          }
          if (state.origin) {
            const [sx, sy, tx, ty] = current.matrix;
            current.origin = [tx + sx * state.origin[0], ty + sy * state.origin[1]];
            if (!current.origin.every(supportedCoordinate)) unsupported();
          }
          if (state.black) current.black = state.black;
          if (state.undercolor) current.undercolor = state.undercolor;
          break;
        }
        case 'g': case 'k': case 'rg':
          if (!numericComponents(numbers) || numbers.some(component => !Number.isFinite(component) || component < 0 || component > 1)) unsupported();
          if (operator==='g' && numbers[0]!==undefined) current.fill=[0,0,0,1-numbers[0]];
          else if (operator==='k' && isBox(numbers)) current.fill=[...numbers];
          else if (operator==='rg' && numbers.length===3 && numbers[0]!==undefined && numbers[1]!==undefined && numbers[2]!==undefined)
            current.fill=[numbers[0],numbers[1],numbers[2]];
          else unsupported();
          break;
        case 're': {
          if (rect || !isBox(numbers) || !numbers.every(supportedCoordinate)) unsupported();
          const [sx, sy, tx, ty] = current.matrix;
          const [x, y, width, height] = numbers;
          rect = [tx + sx * x, ty + sy * y, sx * width, sy * height];
          if (!rect.every(supportedCoordinate)) unsupported();
          break;
        }
        case 'f': case 'F': case 'f*':
          if (!rect || rectangles.length >= 512) unsupported();
          rectangles.push({ x: rect[0], y: rect[1], width: rect[2], height: rect[3], ink: plateInk(current),
            ...optionalField('state', current.state), origin: current.origin });
          rect = undefined;
          break;
        default:
          unsupported();
      }
    }
  }
  if (stack.length || rect || !screenStates.size) unsupported();
  return { width, height, pageWidth: right - left, pageHeight: top - bottom, left, top, rectangles, screenStates };
}

// ISO 32000 gives Round separate expressions inside and outside the central
// diamond. A radius in that diamond defines either the ink dot or the clear hole.
function roundDotRadiusSquared(coverage: number) {
  const fraction = Math.min(coverage, 1 - coverage);
  if (fraction <= Math.PI / 8) return 4 * fraction / Math.PI;
  let low = .5;
  let high = 1;
  for (let i = 0; i < 20; i++) {
    const squared = (low + high) / 2;
    const corner = squared * Math.acos(Math.sqrt(.5 / squared)) - Math.sqrt((squared - .5) / 2);
    const area = Math.PI * squared / 4 - corner;
    if (area < fraction) low = squared;
    else high = squared;
  }
  return (low + high) / 2;
}

export function renderPdfProcessPlate(model: PdfDocumentModel, page: number, channel: ProcessColorant,
  signal?: AbortSignal) {
  const plate = readPlate(model, page, channel, signal);
  const index = processColorants.indexOf(channel);
  const { width, height, left, top, rectangles, screenStates } = plate;
  const pixels = new Uint8ClampedArray(width * height * 4).fill(255);
  let work = 0;
  for (const rect of rectangles) {
    const screen = rect.state && screenStates.get(rect.state);
    const coverage = rect.ink[index] ?? unsupported();
    if (coverage > 0 && coverage < 1 && !screen) unsupported();
    const x2 = rect.x + rect.width;
    const y2 = rect.y + rect.height;
    const startX = Math.max(0, Math.ceil((Math.min(rect.x, x2) - left) * pixelsPerPoint - .5));
    const endX = Math.min(width, Math.ceil((Math.max(rect.x, x2) - left) * pixelsPerPoint - .5));
    const startY = Math.max(0, Math.ceil((top - Math.max(rect.y, y2)) * pixelsPerPoint - .5));
    const endY = Math.min(height, Math.ceil((top - Math.min(rect.y, y2)) * pixelsPerPoint - .5));
    work += Math.max(0, endX - startX) * Math.max(0, endY - startY);
    if (work > 48_000_000) unsupported();
    const radians = (screen ? screen.angle : 0) * Math.PI / 180;
    const cos = Math.cos(radians);
    const sin = Math.sin(radians);
    const spacing = (screen ? screen.frequency : 0) / 72;
    const radius = roundDotRadiusSquared(coverage);
    for (let y = startY; y < endY; y++) {
      signal?.throwIfAborted();
      const py = top - (y + .5) / pixelsPerPoint - rect.origin[1];
      for (let x = startX; x < endX; x++) {
        const px = left + (x + .5) / pixelsPerPoint - rect.origin[0];
        const u = (px * cos + py * sin) * spacing;
        const v = (-px * sin + py * cos) * spacing;
        const dx = Math.abs(2 * (u - Math.floor(u)) - 1);
        const dy = Math.abs(2 * (v - Math.floor(v)) - 1);
        const inside = dx + dy <= 1;
        const mark = coverage === 1 || coverage > 0 && (coverage <= .5
          ? inside && dx * dx + dy * dy < radius
          : inside || (1 - dx) ** 2 + (1 - dy) ** 2 >= radius);
        const offset = (y * width + x) * 4;
        pixels[offset] = pixels[offset + 1] = pixels[offset + 2] = mark ? 0 : 255;
      }
    }
  }
  return { width, height, dpi, pixels,
    screens: [...screenStates].map(([resource, screen]) => ({ resource, ...screen })) };
}
