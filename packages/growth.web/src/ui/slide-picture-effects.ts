import { numeric, object } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

type RGBA = [number, number, number, number];
type Effect = (samples: Uint8ClampedArray, index: number) => void;
const rasterKinds = new Set(['lum', 'clrChange', 'clrRepl', 'grayscl', 'biLevel', 'duotone']);

function byte(value: number): number { return Math.min(255, Math.max(0, Math.round(value))) }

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

function prepare(effect: Fields): Effect | undefined {
  switch (effect.kind) {
    case 'alphaModFix': {
      const factor = Math.min(100, Math.max(0, numeric(effect.amount))) / 100;
      return (samples, i) => { samples[i + 3] = byte(samples[i + 3]! * factor) };
    }
    case 'lum': {
      const table = luminanceMap(numeric(effect.brightness), numeric(effect.contrast));
      return (samples, i) => {
        for (let c = 0; c < 3; c++) samples[i + c] = table[samples[i + c]!]!;
      };
    }
    case 'clrChange': {
      const from = color(effect.from), to = color(effect.to);
      if (!from || !to) return undefined;
      const compareAlpha = effect.useAlpha === true;
      return (samples, i) => {
        const alpha = samples[i + 3]!;
        if (compareAlpha && alpha !== from[3]) return;
        // Canvas RGB may have been rounded when unpremultiplying a translucent pixel.
        const matches = (channel: number) => {
          const expected = from[channel]!;
          return samples[i + channel] === expected || alpha > 0 && alpha < 255
            && samples[i + channel] === byte(Math.round(expected * alpha / 255) * 255 / alpha);
        };
        if (!matches(0) || !matches(1) || !matches(2)) return;
        for (let c = 0; c < (compareAlpha ? 4 : 3); c++) samples[i + c] = to[c]!;
      };
    }
    case 'clrRepl': {
      const to = color(effect.to);
      if (!to) return undefined;
      return (samples, i) => {
        for (let c = 0; c < 3; c++) samples[i + c] = to[c]!;
        samples[i + 3] = byte(samples[i + 3]! * to[3] / 255);
      };
    }
    case 'grayscl':
    case 'biLevel':
    case 'duotone': {
      const threshold = effect.kind === 'biLevel' ? numeric(effect.threshold) * 255 / 100 : undefined;
      const tones = Array.isArray(effect.colors) ? effect.colors.map(color) : [];
      return (samples, i) => {
        const gray = samples[i]! * .299 + samples[i + 1]! * .587 + samples[i + 2]! * .114;
        if (tones[0] && tones[1]) {
          for (let c = 0; c < 3; c++) samples[i + c] = byte(tones[0][c]! + (tones[1][c]! - tones[0][c]!) * gray / 255);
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
  const data = context.getImageData(0, 0, canvas.width, canvas.height);
  for (const step of effects.map(prepare)) {
    if (step) for (let index = 0; index < data.data.length; index += 4) step(data.data, index);
  }
  context.putImageData(data, 0, 0);
  return canvas.toDataURL('image/png');
}
