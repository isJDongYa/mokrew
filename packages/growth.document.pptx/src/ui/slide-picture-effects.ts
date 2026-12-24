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
import { itemAt, isList, numeric, object } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { shapePaint } from './slide-shape-geometry.js';

type RGBA = [number, number, number, number];
type Effect = (samples: Uint8ClampedArray, index: number) => void;
const rasterKinds = new Set(['lum', 'clrChange', 'clrRepl', 'grayscl', 'biLevel', 'duotone', 'hsl', 'tint', 'fillOverlay']);
const blendModes = new Map<unknown, GlobalCompositeOperation>([
  ['over', 'overlay'], ['mult', 'multiply'], ['screen', 'screen'], ['darken', 'darken'], ['lighten', 'lighten'],
]);

function byte(value: number): number { return Math.min(255, Math.max(0, Math.round(value))) }
function unit(value: number): number { return Math.min(1, Math.max(0, value)) }
function wrapHue(value: number): number { return ((value % 360) + 360) % 360 }

function color(value: unknown): RGBA | undefined {
  const item = object(value);
  const rgb = typeof item.color === 'string' && /^#[\da-f]{6}$/iu.test(item.color) ? Number.parseInt(item.color.slice(1), 16) : undefined;
  if (rgb === undefined) return undefined;
  return [rgb >> 16, (rgb >> 8) & 255, rgb & 255, byte((100 - numeric(item.transparency)) * 255 / 100)];
}

function luminanceMap(brightness: number, contrast: number): Uint8Array {
  const amount = Math.max(-100, Math.min(100, contrast)) * 1.27;
  const slope = amount < 0 ? (128 + amount) / 128 : 128 / (128 - amount);
  const halfBright = Math.max(-100, Math.min(100, brightness)) * 1.275;
  // Office's compound adjustment applies half of the brightness shift on either side of contrast.
  return Uint8Array.from({ length: 256 }, (_, sample) => byte((sample + halfBright - 128) * slope + 128 + halfBright));
}

function writeHsl(samples: Uint8ClampedArray, at: number, hue: number, saturation: number, lightness: number): void {
  const chroma = (1 - Math.abs(2 * lightness - 1)) * saturation;
  const base = lightness - chroma / 2;
  const channel = (offset: number) => {
    const sector = (hue / 30 + offset) % 12;
    return byte(255 * (base + chroma * unit((Math.max(3 - sector, sector - 9) + 1) / 2)));
  };
  samples[at] = channel(0);
  samples[at + 1] = channel(8);
  samples[at + 2] = channel(4);
}

function hueAdjustment(effect: Fields): Effect | undefined {
  const tint = effect.kind === 'tint';
  const hue = wrapHue(numeric(effect.hue));
  const amount = Math.min(1, Math.max(-1, numeric(effect.amount) / 100));
  const saturationScale = 1 + numeric(effect.saturation) / 100;
  const lightnessScale = 1 + numeric(effect.luminance) / 100;
  if (tint ? !amount : !hue && saturationScale === 1 && lightnessScale === 1) return undefined;
  return (samples, at) => {
    const r = itemAt(samples, at) / 255, g = itemAt(samples, at + 1) / 255, b = itemAt(samples, at + 2) / 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b), difference = max - min;
    const lightness = (max + min) / 2;
    const saturation = difference === 0 ? 0 : difference / (1 - Math.abs(2 * lightness - 1));
    const initialHue = difference === 0 ? 0 : wrapHue(60 * (max === r ? (g - b) / difference
      : max === g ? (b - r) / difference + 2 : (r - g) / difference + 4));
    if (tint) {
      if (!saturation) return;
      const delta = wrapHue(hue - initialHue + 180) - 180;
      const opposite = delta > 0 ? delta - 180 : delta + 180;
      // Negative tint moves away from its target and stops at the complementary hue.
      const shift = amount > 0 ? delta * amount : opposite * -amount;
      writeHsl(samples, at, wrapHue(initialHue + shift), saturation, lightness);
      return;
    }
    // Office modulates existing saturation and luminance by each signed percentage.
    writeHsl(samples, at, wrapHue(initialHue + hue), unit(saturation * saturationScale), unit(lightness * lightnessScale));
  };
}

async function overlay(context: CanvasRenderingContext2D, effect: Fields): Promise<void> {
  const mode = blendModes.get(effect.blend);
  if (!mode) return;
  const { width, height } = context.canvas;
  const fill = object(effect.fill);
  if (fill.kind === 'solid') {
    const rgba = color(fill);
    if (!rgba) return;
    const [red, green, blue, alpha] = rgba;
    context.save();
    context.globalCompositeOperation = mode;
    context.fillStyle = `rgba(${red},${green},${blue},${alpha / 255})`;
    context.fillRect(0, 0, width, height);
    context.restore();
    return;
  }
  if (fill.kind !== 'pattern' && fill.kind !== 'gradient') return;
  const namespace = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(namespace, 'svg');
  svg.setAttribute('width', String(width));
  svg.setAttribute('height', String(height));
  const defs = document.createElementNS(namespace, 'defs');
  const rect = document.createElementNS(namespace, 'rect');
  rect.setAttribute('width', String(width));
  rect.setAttribute('height', String(height));
  rect.setAttribute('fill', shapePaint(defs, fill, width, height, 0, async () => '', 'none', 1));
  svg.append(defs, rect);
  const paint = new Image();
  paint.src = 'data:image/svg+xml,' + encodeURIComponent(new XMLSerializer().serializeToString(svg));
  await paint.decode();
  context.save();
  context.globalCompositeOperation = mode;
  context.drawImage(paint, 0, 0);
  context.restore();
}

function prepare(effect: Fields): Effect | undefined {
  switch (effect.kind) {
    case 'hsl':
    case 'tint': return hueAdjustment(effect);
    case 'alphaModFix': {
      const factor = Math.min(100, Math.max(0, numeric(effect.amount))) / 100;
      return (samples, i) => { samples[i + 3] = byte(itemAt(samples, i + 3) * factor) };
    }
    case 'lum': {
      const table = luminanceMap(numeric(effect.brightness), numeric(effect.contrast));
      return (samples, i) => {
        for (let c = 0; c < 3; c++) samples[i + c] = itemAt(table, itemAt(samples, i + c));
      };
    }
    case 'clrChange': {
      const from = color(effect.from), to = color(effect.to);
      if (!from || !to) return undefined;
      const compareAlpha = effect.useAlpha === true;
      return (samples, i) => {
        const alpha = itemAt(samples, i + 3);
        if (compareAlpha && alpha !== from[3]) return;
        // Canvas RGB may have been rounded when unpremultiplying a translucent pixel.
        const matches = (channel: number) => {
          const expected = itemAt(from, channel);
          return samples[i + channel] === expected || alpha > 0 && alpha < 255
            && samples[i + channel] === byte(Math.round(expected * alpha / 255) * 255 / alpha);
        };
        if (!matches(0) || !matches(1) || !matches(2)) return;
        for (let c = 0; c < (compareAlpha ? 4 : 3); c++) samples[i + c] = itemAt(to, c);
      };
    }
    case 'clrRepl': {
      const to = color(effect.to);
      if (!to) return undefined;
      return (samples, i) => {
        for (let c = 0; c < 3; c++) samples[i + c] = itemAt(to, c);
        samples[i + 3] = byte(itemAt(samples, i + 3) * to[3] / 255);
      };
    }
    case 'grayscl':
    case 'biLevel':
    case 'duotone': {
      const threshold = effect.kind === 'biLevel' ? numeric(effect.threshold) * 255 / 100 : undefined;
      const tones = isList(effect.colors) ? effect.colors.map(color) : [];
      return (samples, i) => {
        const gray = itemAt(samples, i) * .299 + itemAt(samples, i + 1) * .587 + itemAt(samples, i + 2) * .114;
        if (tones[0] && tones[1]) {
          for (let c = 0; c < 3; c++) samples[i + c] = byte(itemAt(tones[0], c) + (itemAt(tones[1], c) - itemAt(tones[0], c)) * gray / 255);
        } else {
          const shade = threshold === undefined ? byte(gray) : gray >= threshold ? 255 : 0;
          samples[i] = samples[i + 1] = samples[i + 2] = shade;
        }
      };
    }
  }
  return undefined;
}

export function slidePictureNeedsRaster(effects: Fields[]): boolean {
  return effects.some(effect => typeof effect.kind === 'string' && rasterKinds.has(effect.kind));
}

export async function renderSlidePictureEffects(src: string, effects: Fields[]): Promise<string> {
  const image = new Image();
  image.src = src;
  await image.decode();
  const canvas = document.createElement('canvas');
  const scale = Math.min(1, Math.sqrt(8_000_000 / (image.naturalWidth * image.naturalHeight)),
    8192 / Math.max(image.naturalWidth, image.naturalHeight));
  canvas.width = Math.max(1, Math.round(image.naturalWidth * scale));
  canvas.height = Math.max(1, Math.round(image.naturalHeight * scale));
  const context = canvas.getContext('2d', { willReadFrequently: true });
  if (!context) return src;
  context.imageSmoothingEnabled = false;
  context.drawImage(image, 0, 0, canvas.width, canvas.height);
  let data: ImageData | undefined;
  for (const effect of effects) {
    if (effect.kind === 'fillOverlay') {
      if (data) context.putImageData(data, 0, 0);
      await overlay(context, effect);
      data = undefined;
      continue;
    }
    const step = prepare(effect);
    if (!step) continue;
    data ??= context.getImageData(0, 0, canvas.width, canvas.height);
    for (let index = 0; index < data.data.length; index += 4) step(data.data, index);
  }
  if (data) context.putImageData(data, 0, 0);
  return canvas.toDataURL('image/png');
}
