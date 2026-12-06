export type DrawingPoint = { readonly x: number; readonly y: number };
export type DrawingBounds = DrawingPoint & { readonly width: number; readonly height: number };
export type DrawingTransform = {
  readonly bounds: DrawingBounds;
  readonly rotation?: number;
  readonly flipHorizontal?: boolean;
  readonly flipVertical?: boolean;
};

type Affine = readonly [a: number, b: number, c: number, d: number, x: number, y: number];

export type DrawingFrame = {
  readonly group?: string;
  readonly parent?: DrawingFrame;
  readonly toPage?: Affine;
  readonly fromPage?: Affine;
};

const identity: Affine = [1, 0, 0, 1, 0, 0];
export const pageFrame: DrawingFrame = { toPage: identity, fromPage: identity };

function transform(matrix: Affine, point: DrawingPoint): DrawingPoint {
  const [a, b, c, d, x, y] = matrix;
  return { x: a * point.x + c * point.y + x, y: b * point.x + d * point.y + y };
}

function compose(outer: Affine, inner: Affine): Affine {
  const [a, b, c, d, x, y] = outer;
  const [e, f, g, h, u, v] = inner;
  return [a * e + c * f, b * e + d * f, a * g + c * h, b * g + d * h, a * u + c * v + x, b * u + d * v + y];
}

function invert(matrix: Affine): Affine | undefined {
  const [a, b, c, d, x, y] = matrix;
  const determinant = a * d - b * c;
  if (!Number.isFinite(determinant) || determinant === 0) return;
  const result: Affine = [d / determinant, -b / determinant, -c / determinant, a / determinant,
    (c * y - d * x) / determinant, (b * x - a * y) / determinant];
  return result.every(Number.isFinite) ? result : undefined;
}

function shapeTransform(shape: DrawingTransform): Affine {
  const { x, y, width, height } = shape.bounds;
  const radians = (shape.rotation ?? 0) * Math.PI / 180;
  const cos = Math.cos(radians), sin = Math.sin(radians);
  const flipX = shape.flipHorizontal ? -1 : 1, flipY = shape.flipVertical ? -1 : 1;
  const a = cos * flipX, b = sin * flipX, c = -sin * flipY, d = cos * flipY;
  return [a, b, c, d, x + width / 2 - a * width / 2 - c * height / 2, y + height / 2 - b * width / 2 - d * height / 2];
}

export function pointInParent(shape: DrawingTransform, point: DrawingPoint): DrawingPoint {
  return transform(shapeTransform(shape), point);
}

export type DrawingCrop = Readonly<Record<'left' | 'right' | 'top' | 'bottom', number>>;

export function cropDrawingFrame(shape: DrawingTransform, previous: DrawingCrop, next: DrawingCrop): DrawingBounds {
  const { width, height } = shape.bounds;
  const visibleWidth = 100 - previous.left - previous.right;
  const visibleHeight = 100 - previous.top - previous.bottom;
  if (visibleWidth <= 0 || visibleHeight <= 0 || width <= 0 || height <= 0) {
    throw new RangeError('PPTX picture has no visible crop frame');
  }
  const nextWidth = width * (100 - next.left - next.right) / visibleWidth;
  const nextHeight = height * (100 - next.top - next.bottom) / visibleHeight;
  const center = pointInParent(shape, {
    x: (next.left - previous.left) / visibleWidth * width + nextWidth / 2,
    y: (next.top - previous.top) / visibleHeight * height + nextHeight / 2,
  });
  const bounds = {
    x: Math.round(center.x - nextWidth / 2), y: Math.round(center.y - nextHeight / 2),
    width: Math.max(1, Math.round(nextWidth)), height: Math.max(1, Math.round(nextHeight)),
  };
  if (!Object.values(bounds).every(Number.isSafeInteger)) throw new RangeError('PPTX picture crop frame is out of range');
  return Object.freeze(bounds);
}

/** DrawingML maps chOff/chExt to off/ext before applying the group's flips and rotation. */
export function childDrawingFrame(parent: DrawingFrame, group: string, shape: DrawingTransform, children?: DrawingBounds): DrawingFrame {
  const childWidth = children?.width || shape.bounds.width;
  const childHeight = children?.height || shape.bounds.height;
  if (!parent.toPage || childWidth <= 0 || childHeight <= 0 || shape.bounds.width <= 0 || shape.bounds.height <= 0) {
    return { group, parent };
  }
  const xScale = shape.bounds.width / childWidth;
  const yScale = shape.bounds.height / childHeight;
  const local = compose(shapeTransform(shape), [xScale, 0, 0, yScale, -(children?.x ?? 0) * xScale, -(children?.y ?? 0) * yScale]);
  const toPage = compose(parent.toPage, local);
  return { group, parent, toPage, fromPage: invert(toPage) };
}

export function convertDrawingPoint(point: DrawingPoint, from: DrawingFrame, to: DrawingFrame): DrawingPoint | undefined {
  if (from === to) return point;
  if (!from.toPage || !to.fromPage) return;
  const projected = transform(to.fromPage, transform(from.toPage, point));
  return Number.isFinite(projected.x) && Number.isFinite(projected.y) ? projected : undefined;
}

export function isInDrawingGroup(frame: DrawingFrame, shapeId: string): boolean {
  for (let parent: DrawingFrame | undefined = frame; parent; parent = parent.parent) {
    if (parent.group === shapeId) return true;
  }
  return false;
}
