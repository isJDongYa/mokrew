import { readDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';

export function readWordShapeGeometry(properties: Parameters<typeof readDrawingShapeGeometry>[0], width: number, height: number) {
  return width > 0 && height > 0 ? readDrawingShapeGeometry(properties, width, height) : undefined;
}
