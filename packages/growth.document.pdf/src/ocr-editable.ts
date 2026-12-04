import { resolvePdfSystemFont } from './engine/pdfRuntime/font/pdfSystemFonts.js';

type OutlineOperation = 'm' | 'l' | 'c' | 'h';
type OutlineSegment = [OutlineOperation, ...number[]];
type FontPath =
  | { type: 'moveTo' | 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' };
type Glyph = { width: number; path: OutlineSegment[] };
type Color = [number, number, number];
type Raster = { width: number; height: number; data: Uint8ClampedArray };

export function editableOcrGlyphs(lines: string[], environment: Parameters<typeof resolvePdfSystemFont>[1]) {
  const glyphs: Record<string, Glyph> = {};
  const characters = new Set(lines.flatMap(line => Array.from(line)));
  if (characters.size > 4096) throw new RangeError('Too many different characters in the editable OCR text');
  for (const char of characters) {
    if (/^\s$/u.test(char)) { glyphs[char] = { width: 278, path: [] }; continue }
    const codePoint = char.codePointAt(0);
    let selected: Glyph | undefined;
    for (const family of ['Helvetica', 'SimSun']) {
      resolvePdfSystemFont(family, environment, ({ trueTypeFont }) => {
        const id = trueTypeFont?.glyphIndexForCodePoint(codePoint);
        if (!id) return false;
        const outline: FontPath[] | undefined = trueTypeFont.glyphPath(id);
        const width = trueTypeFont.advanceWidth(id);
        if (!outline?.length || width === null) return false;
        const scale = 1000 / trueTypeFont.unitsPerEm;
        const point = (number: number) => Math.round(number * scale * 1000) / 1000;
        const path = outline.map((step): OutlineSegment => {
          if (step.type === 'moveTo' || step.type === 'lineTo') return [step.type === 'moveTo' ? 'm' : 'l', point(step.x), point(step.y)];
          if (step.type === 'curveTo') return ['c', point(step.x1), point(step.y1), point(step.x2), point(step.y2), point(step.x3), point(step.y3)];
          return ['h'];
        });
        selected = { width: point(width), path };
        return true;
      });
      if (selected) break;
    }
    if (!selected) throw new Error('No local outline font can render OCR character ' + char + ' (U+' + codePoint?.toString(16).toUpperCase() + ')');
    glyphs[char] = selected;
  }
  return glyphs;
}

export function editableOcrColors(image: Raster, rect: number[], width: number, height: number): { background: Color; color: Color } {
  const left = Math.max(0, Math.floor(rect[0]! / width * image.width));
  const right = Math.min(image.width - 1, Math.ceil(rect[2]! / width * image.width) - 1);
  const top = Math.max(0, Math.floor((1 - rect[3]! / height) * image.height));
  const bottom = Math.min(image.height - 1, Math.ceil((1 - rect[1]! / height) * image.height) - 1);
  if (left > right || top > bottom) return { background: [1, 1, 1], color: [0, 0, 0] };
  const edge: Color[] = [], interior: Color[] = [];
  const strideX = Math.max(1, Math.floor((right - left) / 120));
  const strideY = Math.max(1, Math.floor((bottom - top) / 30));
  const sample = (x: number, y: number): Color => {
    const offset = (y * image.width + x) * 4;
    return [image.data[offset]! / 255, image.data[offset + 1]! / 255, image.data[offset + 2]! / 255];
  };
  for (let x = left; x <= right; x += strideX) {
    edge.push(sample(x, top), sample(x, bottom));
    for (let y = top; y <= bottom; y += strideY) interior.push(sample(x, y));
  }
  for (let y = top; y <= bottom; y += strideY) edge.push(sample(left, y), sample(right, y));
  const luminance = ([r, g, b]: Color) => .213 * r + .715 * g + .072 * b;
  const background = edge.sort((a, b) => luminance(a) - luminance(b))[Math.floor(edge.length / 2)] ?? [1, 1, 1];
  const difference = (color: Color) => Math.abs(luminance(color) - luminance(background));
  const ink = interior.sort((a, b) => difference(b) - difference(a))[Math.floor(interior.length * .10)];
  return { background, color: ink && difference(ink) > .12 ? ink : luminance(background) > .5 ? [0, 0, 0] : [1, 1, 1] };
}
