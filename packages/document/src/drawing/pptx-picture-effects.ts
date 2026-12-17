// Pixel-space operations shared by the PPTX preview and native picture transaction.
type Pixels = { width: number; height: number; data: Uint8ClampedArray };

export const PPTX_PICTURE_MAXIMUM_AXIS = 4096;

/** Lay out a single PNG in source pixels, preserving selection order. */
export function pictureStitchPlan(images: readonly { width: number; height: number }[], horizontal: boolean) {
  if (images.length < 2 || images.length > PPTX_PICTURE_MAXIMUM_AXIS || images.some(image =>
    !Number.isFinite(image.width) || !Number.isFinite(image.height) || image.width <= 0 || image.height <= 0)) {
    throw new RangeError('Invalid dimensions for stitching pictures');
  }
  const common = Math.min(...images.map(image => horizontal ? image.height : image.width));
  const lengths = images.map(image => common * (horizontal ? image.width / image.height : image.height / image.width));
  const total = lengths.reduce((sum, length) => sum + length, 0);
  const maxAxis = PPTX_PICTURE_MAXIMUM_AXIS;
  const scale = Math.min(1, (maxAxis - images.length) / total, maxAxis / common);
  const widths = lengths.map(length => Math.max(1, Math.floor(length * scale)));
  const length = widths.reduce((sum, value) => sum + value, 0);
  const across = Math.max(1, Math.floor(common * scale));
  let offset = 0;
  const boxes = widths.map(span => {
    const start = offset;
    offset += span;
    return horizontal ? { x: start, y: 0, width: span, height: across } : { x: 0, y: start, width: across, height: span };
  });
  return { width: horizontal ? length : across, height: horizontal ? across : length, boxes };
}

/** Estimate the corrective rotation of scanned lines. Work on a bounded thumbnail. */
export function pictureCorrection({ width, height, data }: Pixels): number {
  if (Math.min(width, height) < 16) return 0;
  const gray = new Uint8Array(width * height);
  for (let p = 0; p < gray.length; p++) {
    const i = p * 4;
    const light = (data[i]! * 54 + data[i+1]! * 183 + data[i+2]! * 19) / 256;
    gray[p] = 255 - (255 - light) * data[i+3]! / 255;
  }
  // Horizontal contrast edges vote for straight lines. Skip the outer picture frame.
  const xs: number[] = [], ys: number[] = [];
  for (let y = 2; y < height-2; y++) {
    for (let x = 2; x < width-2; x++) {
      const i = y * width + x;
      const dy = Math.abs(gray[i-width]! - gray[i+width]!);
      if (dy >= 40 && dy > Math.abs(gray[i-1]! - gray[i+1]!)) {
        xs.push(x - width / 2); ys.push(y);
      }
    }
  }
  if (xs.length < Math.max(30, width / 3)) return 0;
  const bins = new Float64Array(width + height + 2);
  const stride = Math.ceil(xs.length / 24000);
  function projection(degrees: number) {
    bins.fill(0);
    const slope = Math.tan(degrees * Math.PI / 180);
    for (let i = 0; i < xs.length; i += stride) {
      const row = ys[i]! + width / 2 + xs[i]! * slope;
      const low = Math.floor(row);
      bins[low]! += 1 - (row - low);
      bins[low+1]! += row - low;
    }
    let energy = 0;
    for (const count of bins) energy += count * count;
    return energy;
  }
  const upright = projection(0);
  let best = upright, degrees = 0, sum = 0;
  for (let d = -20; d <= 20; d++) {
    const score = projection(d);
    sum += score;
    if (score > best) { best = score; degrees = d }
  }
  const coarse = degrees;
  for (let i = -9; i <= 9; i++) {
    const d = coarse + i / 10;
    if (Math.abs(d) > 20) continue;
    const score = projection(d);
    if (score > best) { best = score; degrees = d }
  }
  return best > upright * 1.08 && best > sum / 41 * 1.3 ? degrees : 0;
}

/** Four-neighbour unsharp mask. Hidden colours must not bleed through an alpha edge. */
export function sharpenPicture({ width, height, data }: Pixels, amount: number): void {
  const row = width * 4;
  const original = data.slice();
  const weight = amount / 400;
  for (let y = 1; y < height-1; y++) {
    for (let i = y * row + 4; i < (y+1) * row - 4; i += 4) {
      if (!original[i+3]) continue;
      for (let c = i; c < i+3; c++) {
        const v = original[c]!;
        const detail = (v - original[c-row]!) * original[i-row+3]! + (v - original[c+row]!) * original[i+row+3]!
          + (v - original[c-4]!) * original[i-1]! + (v - original[c+4]!) * original[i+7]!;
        data[c] = v + detail * weight / 255;
      }
    }
  }
}

export type PictureStamp = {
  x: number; y: number; size: number; angle: number; opacity: number;
  tile: boolean; gap: number; color: string; font: string; text: string;
};

type Paint<Image> = {
  save(): void; restore(): void; translate(x: number, y: number): void; rotate(angle: number): void;
  drawImage(image: Image, x: number, y: number, width: number, height: number): void;
  fillText(text: string, x: number, y: number, maxWidth: number): void;
  measureText(text: string): { width: number };
  font: string; fillStyle: unknown; globalAlpha: number; textBaseline: string;
};

// Sizes and gaps are relative to the short edge. Anchors use the rotated bounding box.
export function stampPicture<Image extends { width: number; height: number }>(
  context: Paint<Image>, width: number, height: number, stamp: PictureStamp, image?: Image,
) {
  const unit = Math.min(width, height) / 100;
  const angle = stamp.angle * Math.PI / 180;
  const sin = Math.abs(Math.sin(angle)), cos = Math.abs(Math.cos(angle));
  context.save();
  try {
    context.font = (unit * stamp.size) + 'px "' + stamp.font + '", sans-serif';
    const h = unit * stamp.size;
    const w = image ? h * image.width / image.height : context.measureText(stamp.text).width;
    const boxW = cos * w + sin * h, boxH = cos * h + sin * w;
    const fit = Math.min(1, width / boxW, height / boxH);
    const dx = boxW * fit + unit * stamp.gap, dy = boxH * fit + unit * stamp.gap;
    const cx = boxW * fit / 2 + (width - boxW * fit) * stamp.x / 100;
    const cy = boxH * fit / 2 + (height - boxH * fit) * stamp.y / 100;
    if (!(w > 0 && h > 0) || stamp.tile && (width/dx+2) * (height/dy+2) > 4096) {
      throw new RangeError('Increase picture stamp size or spacing');
    }
    context.font = (h * fit) + 'px "' + stamp.font + '", sans-serif';
    context.textBaseline = 'middle';
    context.fillStyle = stamp.color;
    context.globalAlpha = stamp.opacity / 100;
    const firstX = stamp.tile ? cx - Math.ceil(cx / dx) * dx : cx;
    const firstY = stamp.tile ? cy - Math.ceil(cy / dy) * dy : cy;
    for (let y = firstY; y <= height + dy / 2; y += dy) {
      for (let x = firstX; x <= width + dx / 2; x += dx) {
        context.save();
        context.translate(x, y);
        context.rotate(angle);
        if (image) context.drawImage(image, -w*fit/2, -h*fit/2, w*fit, h*fit);
        else context.fillText(stamp.text, -w*fit/2, 0, w*fit);
        context.restore();
        if (!stamp.tile) break;
      }
      if (!stamp.tile) break;
    }
  } finally { context.restore() }
}

export function findBackground(image: Pixels, tolerance: number) {
  const { width,height,data } = image;
  const bins = new Map<number,{ count:number; red:number; green:number; blue:number }>();
  const perimeter = (visit: (index: number) => void) => {
    for (let x=0; x<width; x++) { visit(x); visit((height-1)*width+x) }
    for (let y=1; y<height-1; y++) { visit(y*width); visit(y*width+width-1) }
  };
  perimeter(index => {
    const i=index*4;
    if (data[i+3]! < 12) return;
    const red=data[i]!,green=data[i+1]!,blue=data[i+2]!;
    const bin = (red>>4)<<8 | (green>>4)<<4 | (blue>>4);
    const row = bins.get(bin) ?? { count:0,red:0,green:0,blue:0 };
    row.count++; row.red+=red; row.green+=green; row.blue+=blue;
    bins.set(bin,row);
  });
  const ordered = [...bins.values()].sort((a,b) => b.count-a.count);
  const largest = ordered[0]?.count ?? 1;
  const palette = ordered.slice(0,6).filter(bin => bin.count > largest*.16)
    .map(bin => [bin.red/bin.count,bin.green/bin.count,bin.blue/bin.count] as const);
  const maximum = tolerance*tolerance*3;
  const states = new Uint8Array(width*height);
  const queue = new Uint32Array(states.length);
  let read=0,write=0,removed=0;
  function add(index: number) {
    if (states[index]) return;
    const i=index*4;
    const r=data[i]!,g=data[i+1]!,b=data[i+2]!,a=data[i+3]!;
    const similar = a<12 || palette.some(([red,green,blue]) =>
      (r-red)**2+(g-green)**2+(b-blue)**2 <= maximum);
    states[index] = similar ? 1 : 2;
    if (!similar) return;
    queue[write++] = index;
    if (a>=12) removed++;
  }
  perimeter(add);
  while (read<write) {
    const index=queue[read++]!;
    const column=index%width;
    if (column) add(index-1);
    if (column<width-1) add(index+1);
    if (index>=width) add(index-width);
    if (index+width<states.length) add(index+width);
  }
  return { mask:states,remaining:states.length-write,removed };
}

type Extent = { width: number; height: number };
type Photo = { bounds: Extent; rotation?: number };
/** Fit the actual oriented rectangle in each cell. Keep the individual pictures editable. */
export function pictureLayout(page: Extent, pictures: readonly Photo[], columns: number, gapPercent: number) {
  const count = pictures.length;
  if (count < 2 || count > 16 || !Number.isInteger(columns) || columns < 1 || columns > count
    || !Number.isFinite(gapPercent) || gapPercent < 0 || gapPercent > 10) throw new RangeError('Invalid picture layout');
  const rows = Math.ceil(count / columns);
  const gap = gapPercent * Math.min(page.width, page.height) / 100;
  const width = (page.width - gap * (columns + 1)) / columns;
  const height = (page.height - gap * (rows + 1)) / rows;
  if (!(width >= 1 && height >= 1)) throw new RangeError('Reduce the space between pictures');
  return pictures.map(({ bounds, rotation }, i) => {
    const radians = (rotation ?? 0) * Math.PI / 180;
    const c = Math.abs(Math.cos(radians)), s = Math.abs(Math.sin(radians));
    const scale = Math.min(width / (bounds.width * c + bounds.height * s), height / (bounds.height * c + bounds.width * s));
    if (!(bounds.width > 0 && bounds.height > 0 && Number.isFinite(scale))) throw new RangeError('Invalid source size');
    const row = Math.floor(i / columns);
    const inRow = Math.min(count - row*columns, columns);
    const left = gap + (i % columns + (columns - inRow)/2) * (width + gap);
    const top = gap + row * (height + gap);
    const w = Math.max(1, Math.round(bounds.width * scale));
    const h = Math.max(1, Math.round(bounds.height * scale));
    return { x: Math.round(left + (width - w)/2), y: Math.round(top + (height - h)/2), width: w, height: h };
  });
}

export { pictureCarousel, pictureCarouselSpeeds, pictureCarouselStyles } from './pptx-picture-carousel.js';
export type { PictureCarouselOptions } from './pptx-picture-carousel.js';
