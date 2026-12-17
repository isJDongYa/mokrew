import { pointInParent } from '@mokrew/document/drawing/drawing-frame';
import type { DrawingBounds, DrawingTransform } from '@mokrew/document/drawing/drawing-frame';

export * from '@mokrew/document/drawing/drawing-frame';

export type DrawingCrop = Readonly<Record<'left' | 'right' | 'top' | 'bottom', number>>;

export function validatedDrawingCrop(value: unknown): DrawingCrop {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('PPTX image crop must be an object');
  const sides = value as Record<string, unknown>;
  const percent = (side: string) => {
    const candidate = sides[side];
    if (typeof candidate !== 'number' || !Number.isFinite(candidate) || candidate < -2_147_483.648 || candidate > 100) {
      throw new TypeError(`PPTX crop.${side} is outside the supported percentage range`);
    }
    return Math.round(candidate * 1000) / 1000;
  };
  const crop = { left: percent('left'), top: percent('top'), right: percent('right'), bottom: percent('bottom') };
  const visible = (a: number, b: number) => Math.max(0, Math.round(a * 1000)) + Math.max(0, Math.round(b * 1000)) < 100_000;
  if (!visible(crop.left, crop.right)) throw new RangeError('PPTX horizontal image crop must leave visible content');
  if (!visible(crop.top, crop.bottom)) throw new RangeError('PPTX vertical image crop must leave visible content');
  return Object.freeze(crop);
}

export function localDrawingBounds(shape: DrawingTransform, frame: DrawingBounds): DrawingBounds {
  if (!frame || ![frame.x, frame.y, frame.width, frame.height].every(Number.isFinite)
    || frame.width <= 0 || frame.height <= 0) throw new RangeError('PPTX picture crop frame is invalid');
  const center = pointInParent(shape, { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 });
  const bounds = {
    x: Math.round(center.x - frame.width / 2), y: Math.round(center.y - frame.height / 2),
    width: Math.max(1, Math.round(frame.width)), height: Math.max(1, Math.round(frame.height)),
  };
  if (!Object.values(bounds).every(Number.isSafeInteger)) throw new RangeError('PPTX picture crop frame is out of range');
  return Object.freeze(bounds);
}

export function cropDrawingFrame(shape: DrawingTransform, previous: DrawingCrop, next: DrawingCrop): DrawingBounds {
  const { width, height } = shape.bounds;
  const visibleWidth = 100 - previous.left - previous.right;
  const visibleHeight = 100 - previous.top - previous.bottom;
  if (visibleWidth <= 0 || visibleHeight <= 0 || width <= 0 || height <= 0) {
    throw new RangeError('PPTX picture has no visible crop frame');
  }
  return localDrawingBounds(shape, {
    x: (next.left - previous.left) / visibleWidth * width,
    y: (next.top - previous.top) / visibleHeight * height,
    width: width * (100 - next.left - next.right) / visibleWidth,
    height: height * (100 - next.top - next.bottom) / visibleHeight,
  });
}
