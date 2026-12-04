// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/shapeArrangement.mjs
import { ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

const ALIGNMENTS = new Set(['left', 'center', 'right', 'top', 'middle', 'bottom']);
const DIRECTIONS = new Set(['horizontal', 'vertical']);

export function arrangeTopLevelPptxShapes({ shapes, command }) {
  const minimum = command.kind === 'presentation.distributeShapes' ? 3 : 2;
  const ids = shapeIds(command.shapeIds, minimum);
  const selected = ids.map((id) => {
    const shape = shapes.find((candidate) => shapeIdentity(candidate) === id);
    if (!shape) throw new Error(`PPTX top-level shape was not found: ${id}`);
    return { shape, bounds: shapeBounds(shape) };
  });
  if (command.kind === 'presentation.alignShapes') alignShapes(selected, command.alignment);
  else if (command.kind === 'presentation.distributeShapes') distributeShapes(selected, command.direction);
  else if (command.kind === 'presentation.translateShapes') translateShapes(selected, command.deltaX, command.deltaY);
  else if (command.kind === 'presentation.scaleShapes') scaleShapes(selected, command.bounds);
  else if (command.kind === 'presentation.rotateShapes') rotateShapes(selected, command.deltaDegrees);
  else throw new Error(`Unsupported PPTX shape arrangement command: ${command.kind}`);
}

function translateShapes(selected, deltaX, deltaY) {
  const x = safeInteger(deltaX, 'translation deltaX');
  const y = safeInteger(deltaY, 'translation deltaY');
  if (x === 0 && y === 0) throw new RangeError('PPTX shape translation must move at least one axis');
  for (const item of selected) {
    setShapePosition(
      item.shape,
      safeInteger(item.bounds.x + x, 'translated x'),
      safeInteger(item.bounds.y + y, 'translated y'),
    );
  }
}

function scaleShapes(selected, target) {
  const source = selectionBounds(selected);
  const bounds = {
    x: safeInteger(target?.x, 'selection x'),
    y: safeInteger(target?.y, 'selection y'),
    width: positiveInteger(target?.width, 'selection width'),
    height: positiveInteger(target?.height, 'selection height'),
  };
  if (source.x === bounds.x && source.y === bounds.y
    && source.width === bounds.width && source.height === bounds.height) {
    throw new RangeError('PPTX shape scale must change the selection bounds');
  }
  for (const item of selected) {
    const left = scaleCoordinate(item.bounds.x, source.x, source.width, bounds.x, bounds.width);
    const top = scaleCoordinate(item.bounds.y, source.y, source.height, bounds.y, bounds.height);
    const right = scaleCoordinate(item.bounds.x + item.bounds.width, source.x, source.width, bounds.x, bounds.width);
    const bottom = scaleCoordinate(item.bounds.y + item.bounds.height, source.y, source.height, bounds.y, bounds.height);
    setShapeBounds(item.shape, left, top, Math.max(1, right - left), Math.max(1, bottom - top));
  }
}

function rotateShapes(selected, deltaDegrees) {
  const delta = Number(deltaDegrees);
  if (!Number.isFinite(delta)) throw new TypeError('PPTX shape rotation deltaDegrees must be finite');
  if (delta === 0 || delta % 360 === 0) throw new RangeError('PPTX shape rotation must change the selection');
  const source = selectionBounds(selected);
  const centerX = source.x + source.width / 2;
  const centerY = source.y + source.height / 2;
  const radians = delta * Math.PI / 180;
  const cosine = Math.cos(radians);
  const sine = Math.sin(radians);
  for (const item of selected) {
    const itemCenterX = item.bounds.x + item.bounds.width / 2;
    const itemCenterY = item.bounds.y + item.bounds.height / 2;
    const relativeX = itemCenterX - centerX;
    const relativeY = itemCenterY - centerY;
    const nextCenterX = centerX + relativeX * cosine - relativeY * sine;
    const nextCenterY = centerY + relativeX * sine + relativeY * cosine;
    setShapePosition(
      item.shape,
      safeInteger(Math.round(nextCenterX - item.bounds.width / 2), 'rotated x'),
      safeInteger(Math.round(nextCenterY - item.bounds.height / 2), 'rotated y'),
    );
    setShapeRotation(item.shape, normalizedDegrees(item.bounds.rotation + delta));
  }
}

function selectionBounds(selected) {
  const x = Math.min(...selected.map(({ bounds }) => bounds.x));
  const y = Math.min(...selected.map(({ bounds }) => bounds.y));
  const right = Math.max(...selected.map(({ bounds }) => bounds.x + bounds.width));
  const bottom = Math.max(...selected.map(({ bounds }) => bounds.y + bounds.height));
  return { x, y, width: right - x, height: bottom - y };
}

function scaleCoordinate(value, sourceStart, sourceSize, targetStart, targetSize) {
  return safeInteger(targetStart + Math.round((value - sourceStart) * targetSize / sourceSize), 'scaled coordinate');
}

function alignShapes(selected, alignment) {
  if (!ALIGNMENTS.has(alignment)) throw new TypeError(`PPTX shape alignment is unsupported: ${alignment}`);
  const left = Math.min(...selected.map(({ bounds }) => bounds.x));
  const right = Math.max(...selected.map(({ bounds }) => bounds.x + bounds.width));
  const top = Math.min(...selected.map(({ bounds }) => bounds.y));
  const bottom = Math.max(...selected.map(({ bounds }) => bounds.y + bounds.height));
  for (const item of selected) {
    const next = { ...item.bounds };
    if (alignment === 'left') next.x = left;
    if (alignment === 'center') next.x = Math.round((left + right - next.width) / 2);
    if (alignment === 'right') next.x = right - next.width;
    if (alignment === 'top') next.y = top;
    if (alignment === 'middle') next.y = Math.round((top + bottom - next.height) / 2);
    if (alignment === 'bottom') next.y = bottom - next.height;
    setShapePosition(item.shape, next.x, next.y);
  }
}

function distributeShapes(selected, direction) {
  if (!DIRECTIONS.has(direction)) throw new TypeError(`PPTX shape distribution direction is unsupported: ${direction}`);
  const horizontal = direction === 'horizontal';
  const position = ({ bounds }) => horizontal ? bounds.x : bounds.y;
  const size = ({ bounds }) => horizontal ? bounds.width : bounds.height;
  const ordered = [...selected].sort((left, right) => position(left) - position(right));
  const start = position(ordered[0]);
  const end = position(ordered.at(-1)) + size(ordered.at(-1));
  const gap = (end - start - ordered.reduce((sum, item) => sum + size(item), 0)) / (ordered.length - 1);
  let cursor = start;
  for (const [index, item] of ordered.entries()) {
    const coordinate = index === ordered.length - 1 ? end - size(item) : Math.round(cursor);
    setShapePosition(item.shape, horizontal ? coordinate : item.bounds.x, horizontal ? item.bounds.y : coordinate);
    cursor += size(item) + gap;
  }
}

function shapeBounds(shape) {
  const transform = firstDescendant(shape, 'xfrm');
  const offset = firstChild(transform, 'off');
  const extent = firstChild(transform, 'ext');
  if (!offset || !extent) throw new Error(`PPTX shape requires an explicit transform for arrangement: ${shapeIdentity(shape)}`);
  return {
    x: safeInteger(attribute(offset, 'x'), 'x'),
    y: safeInteger(attribute(offset, 'y'), 'y'),
    width: positiveInteger(attribute(extent, 'cx'), 'width'),
    height: positiveInteger(attribute(extent, 'cy'), 'height'),
    rotation: Number(attribute(transform, 'rot') ?? 0) / 60_000,
  };
}

function setShapePosition(shape, x, y) {
  const offset = firstChild(firstDescendant(shape, 'xfrm'), 'off');
  setOoxmlAttribute(offset, ooxmlName('', 'x', ''), String(x));
  setOoxmlAttribute(offset, ooxmlName('', 'y', ''), String(y));
}

function setShapeBounds(shape, x, y, width, height) {
  const transform = firstDescendant(shape, 'xfrm');
  const offset = firstChild(transform, 'off');
  const extent = firstChild(transform, 'ext');
  setOoxmlAttribute(offset, ooxmlName('', 'x', ''), String(x));
  setOoxmlAttribute(offset, ooxmlName('', 'y', ''), String(y));
  setOoxmlAttribute(extent, ooxmlName('', 'cx', ''), String(width));
  setOoxmlAttribute(extent, ooxmlName('', 'cy', ''), String(height));
}

function setShapeRotation(shape, rotation) {
  const transform = firstDescendant(shape, 'xfrm');
  setOoxmlAttribute(transform, ooxmlName('', 'rot', ''), rotation === 0 ? undefined : String(Math.round(rotation * 60_000)));
}

function normalizedDegrees(value) {
  const normalized = ((value % 360) + 360) % 360;
  return Math.round(normalized * 10) / 10;
}

function shapeIds(value, minimum) {
  if (!Array.isArray(value) || value.length < minimum || new Set(value).size !== value.length
    || value.some((id) => typeof id !== 'string' || id.length === 0)) {
    throw new TypeError(`PPTX shapeIds must contain at least ${minimum} unique identities`);
  }
  return value;
}

function shapeIdentity(shape) {
  return attribute(firstDescendant(shape, 'cNvPr'), 'id') ?? '';
}

function firstDescendant(node, localName) {
  for (const child of elementChildren(node)) {
    if (child.name.localName === localName) return child;
    const nested = firstDescendant(child, localName);
    if (nested) return nested;
  }
  return undefined;
}

function firstChild(node, localName) {
  return elementChildren(node).find(({ name }) => name.localName === localName);
}

function elementChildren(node) {
  return node?.children?.filter(({ kind }) => kind === 'element') ?? [];
}

function attribute(node, localName) {
  return node?.attributes?.find(({ name }) => name.localName === localName)?.value;
}

function safeInteger(value, name) {
  const number = Number(value);
  if (!Number.isSafeInteger(number)) throw new TypeError(`PPTX shape ${name} must be a safe integer`);
  return number;
}

function positiveInteger(value, name) {
  const number = safeInteger(value, name);
  if (number <= 0) throw new TypeError(`PPTX shape ${name} must be positive`);
  return number;
}
