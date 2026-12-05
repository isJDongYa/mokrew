import { numeric, records } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

export type PdfDecoration = 'header' | 'footer' | 'page-number' | 'bates' | 'watermark';

export function pdfDecorationCommands(snapshot: Fields, kind: PdfDecoration, options: {
  first: number; last: number; text: string; number: number; digits: number; fontSize: number; color: number[];
}): Fields {
  const sizes = records(snapshot.pageSizes);
  const { first, last, text, number, digits, fontSize, color } = options;
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 1 || last < first || last > sizes.length) {
    throw new RangeError('PDF page range is invalid');
  }
  const numbered = kind === 'page-number' || kind === 'bates';
  if (numbered && (!Number.isSafeInteger(number) || number < 0 || !Number.isSafeInteger(number + last - first))) {
    throw new RangeError('PDF page numbering has an invalid starting value');
  }
  if (kind === 'bates' && (!Number.isSafeInteger(digits) || digits < 1 || digits > 12)) {
    throw new RangeError('PDF Bates numbering requires 1–12 digits');
  }
  if ((!numbered && !text.trim()) || text.length > 512 || /[\u0000-\u001f]/u.test(text)
    || !Number.isFinite(fontSize) || fontSize < 6 || fontSize > 96) throw new RangeError('Invalid PDF decoration text or font size');
  const measure = document.createElement('canvas').getContext('2d');
  if (measure) measure.font = fontSize + 'px Arial, Helvetica, sans-serif';
  const commands = sizes.slice(first - 1, last).map((page, index) => {
    const value = numbered ? text + String(number + index).padStart(kind === 'bates' ? digits : 0, '0') : text;
    const rotation = numeric(page.rotation);
    const unit = numeric(page.userUnit) || 1;
    const crop = page.cropBox;
    if (!Array.isArray(crop) || crop.length !== 4) throw new Error('PDF page has no visible bounds');
    const [left, bottom, right, top] = crop.map(numeric) as [number, number, number, number];
    const width = numeric(page.width), height = numeric(page.height);
    const length = measure?.measureText(value).width ?? value.length * fontSize * .55;
    const angle = kind === 'watermark' ? 28 : 0;
    const inline = kind === 'watermark' ? Math.max(12, (width - length * .88) / 2)
      : numbered ? width - 24 - length : 24;
    const block = kind === 'watermark' ? (height + length * .47) / 2 : kind === 'header' ? 24 + fontSize
      : height - (kind === 'bates' ? 44 : 24);
    if (inline < 0 || block < fontSize || block > height || inline + length * (angle ? .88 : 1) > width) {
      throw new RangeError('PDF decoration does not fit its page');
    }
    const i = inline / unit, b = block / unit;
    const point = rotation === 90 ? { x: left + b, y: bottom + i }
      : rotation === 180 ? { x: right - i, y: bottom + b }
      : rotation === 270 ? { x: right - b, y: top - i } : { x: left + i, y: top - b };
    return { operation: 'appendText', pageNumber: first + index, text: value, ...point, fontSize: fontSize / unit,
      color, rotationDegrees: (rotation + angle) % 360 };
  });
  return commands.length === 1 ? commands[0]! : { operation:'batch',edits:commands };
}
