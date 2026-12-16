import { drawingShapePresets } from './shapePresets.js';
import { textWarpPresets } from './textWarpPresets.js';

export type Guide = { name: string; formula: string };
type Point = { x: string; y: string };
type PathCommand = { kind: string; points: Point[]; arc?: { wR: string; hR: string; stAng: string; swAng: string } };
type GeometryPath = { width?: string; height?: string; fill?: string; stroke?: string; commands: PathCommand[] };
type Handle = { kind: 'xy' | 'polar'; position: Point; limits: Record<string,string> };
type Connection = { angle: string; position: Point };
type TextRectangle = { l: string; t: string; r: string; b: string };
export type GeometryDefinition = {
  adjustments: Guide[];
  guides: Guide[];
  handles: Handle[];
  connections?: Connection[];
  textRectangle?: TextRectangle;
  paths: GeometryPath[];
};
type Coordinate = (input: string | undefined) => number;

const units = 60000 * 180 / Math.PI;
const safe = (number: number): number => Number.isFinite(number) && Math.abs(number) < 1e14 ? number : 0;
const fit = (value: number) => Number(safe(value).toFixed(4));

function coordinateResolver(width: number, height: number, definition: GeometryDefinition, overrides: Guide[]): Coordinate {
  const short = Math.min(width,height);
  const values = new Map(Object.entries({ w:width, h:height, b:height, r:width, l:0, t:0,
    hc:width/2, vc:height/2, ss:short, ls:Math.max(width,height) }));
  for (const size of [2,3,4,5,6,8,10,12,16,20,32]) {
    values.set('wd' + size, width/size); values.set('hd' + size, height/size); values.set('ssd' + size, short/size);
  }
  for (const ratio of [2,4,8]) for (const multiplier of [1,3,5,7]) {
    values.set((multiplier === 1 ? '' : multiplier) + 'cd' + ratio, 21600000 * multiplier/ratio);
  }
  const resolve: Coordinate = input => {
    if (!input) return 0;
    return values.get(input) ?? safe(Number(input));
  };
  function compute(formula: string): number {
    const [operation,...sources] = formula.trim().split(/\s+/u);
    const [x=0,y=0,z=0] = sources.map(resolve);
    switch (operation) {
      case '*/': return x*y/z;
      case '+-': return x+y-z;
      case '+/': return (x+y)/z;
      case '?:': return x > 0 ? y : z;
      case 'abs': return Math.abs(x);
      case 'at2': return Math.atan2(y,x)*units;
      case 'cat2': return x*Math.cos(Math.atan2(z,y));
      case 'cos': return x*Math.cos(y/units);
      case 'max': return Math.max(x,y);
      case 'min': return Math.min(x,y);
      case 'mod': return Math.hypot(x,y,z);
      case 'pin': return Math.max(x,Math.min(y,z));
      case 'sat2': return x*Math.sin(Math.atan2(z,y));
      case 'sin': return x*Math.sin(y/units);
      case 'sqrt': return Math.sqrt(x);
      case 'tan': return x*Math.tan(y/units);
      case 'val': return x;
      default: return 0;
    }
  }
  const adjusted = new Map(definition.adjustments.map(guide => [guide.name, guide.formula]));
  for (const guide of overrides) adjusted.set(guide.name,guide.formula);
  for (const [name,formula] of adjusted) values.set(name,safe(compute(formula)));
  for (const { name,formula } of definition.guides) values.set(name,safe(compute(formula)));
  return resolve;
}

function pathOutline(path: GeometryPath, width: number, height: number, coordinate: Coordinate): string {
  const sx = width/(coordinate(path.width) || width || 1);
  const sy = height/(coordinate(path.height) || height || 1);
  const commands: string[] = [];
  let x=0, y=0, startX=0, startY=0;
  const position = (point: Point) => [coordinate(point.x),coordinate(point.y)] as const;
  const transform = (x: number,y: number) => fit(x*sx) + ' ' + fit(y*sy);
  for (const command of path.commands) {
    const kind = command.kind;
    if (kind === 'close') { commands.push('Z'); x=startX; y=startY; continue }
    if (kind === 'arcTo' && command.arc) {
      const rx = coordinate(command.arc.wR), ry = coordinate(command.arc.hR);
      if (!(rx > 0 && ry > 0)) continue;
      const first = coordinate(command.arc.stAng)/units;
      const sweep = Math.max(-2*Math.PI, Math.min(2*Math.PI, coordinate(command.arc.swAng)/units));
      const boundary = (angle: number) => {
        const parameter = Math.atan2(rx*Math.sin(angle), ry*Math.cos(angle));
        return [rx*Math.cos(parameter),ry*Math.sin(parameter)] as const;
      };
      const [firstX,firstY] = boundary(first);
      const centerX=x-firstX, centerY=y-firstY;
      const count = Math.ceil(Math.abs(sweep)/Math.PI);
      for (let step=1;step<=count;step++) {
        const [dx,dy] = boundary(first+sweep*step/count);
        x=centerX+dx; y=centerY+dy;
        commands.push('A '+fit(rx*sx)+' '+fit(ry*sy)+' 0 0 '+(sweep<0 ? 0 : 1)+' '+transform(x,y));
      }
      continue;
    }
    const instruction = kind === 'moveTo' ? 'M' : kind === 'lnTo' ? 'L' : kind === 'quadBezTo' ? 'Q' : kind === 'cubicBezTo' ? 'C' : '';
    const points = command.points.map(position);
    const count = instruction === 'C' ? 3 : instruction === 'Q' ? 2 : 1;
    if (!instruction || points.length !== count) continue;
    [x,y] = points.at(-1)!;
    if (instruction === 'M') { startX=x; startY=y }
    commands.push(instruction + ' ' + points.map(([x,y]) => transform(x,y)).join(' '));
  }
  return commands.join(' ');
}

export type DrawingGeometrySource = { kind: string; preset?: string; source?: GeometryDefinition; adjustments: Guide[] };
export function hasDrawingShapePreset(name: string): boolean {
  return Object.hasOwn(drawingShapePresets, name);
}
const geometryDefinition = ({ preset, source }: DrawingGeometrySource) => source
  ?? (preset && hasDrawingShapePreset(preset) ? drawingShapePresets[preset] : undefined);

export function resolveDrawingShapeGeometry(geometry: DrawingGeometrySource, width: number, height: number) {
  const { preset, source, adjustments: overrides } = geometry;
  const definition = geometryDefinition(geometry);
  if (!definition) return Object.freeze({ kind: 'preset', preset, adjustments: overrides });
  const coordinate = coordinateResolver(width,height,definition,overrides);
  const textRectangle = definition.textRectangle;
  return Object.freeze({
    kind: geometry.kind,
    ...(preset ? { preset } : {}),
    ...(source ? { source } : {}),
    adjustments: source ? definition.adjustments : overrides,
    guides: definition.guides,
    handles: definition.handles.map(handle => ({
      ...handle, x: fit(coordinate(handle.position.x)), y: fit(coordinate(handle.position.y)),
    })),
    connections: definition.connections?.map(site => ({
      ...site, degrees: fit(coordinate(site.angle) / 60_000),
      x: fit(coordinate(site.position.x)), y: fit(coordinate(site.position.y)),
    })) ?? [],
    ...(textRectangle ? { textRectangle, textBounds: {
      left: fit(coordinate(textRectangle.l)), top: fit(coordinate(textRectangle.t)),
      right: fit(coordinate(textRectangle.r)), bottom: fit(coordinate(textRectangle.b)),
    } } : {}),
    view: { width: Math.max(1, width), height: Math.max(1, height) },
    paths: definition.paths.map((path, index) => {
      const pathWidth = coordinate(path.width) || width;
      const pathHeight = coordinate(path.height) || height;
      const points = geometry.kind === 'custom' ? path.commands.flatMap((command, step) =>
        command.points.map((point, pointIndex) => ({
          x: fit(coordinate(point.x) * width / pathWidth), y: fit(coordinate(point.y) * height / pathHeight),
          nativeX: coordinate(point.x), nativeY: coordinate(point.y), step, point: pointIndex, kind: command.kind,
          control: pointIndex < command.points.length - 1,
        }))) : undefined;
      return {
        index, d: pathOutline(path,width,height,coordinate), fill:path.fill ?? 'norm',
        stroke: !['false','0','off'].includes(path.stroke ?? ''),
        width: pathWidth, height: pathHeight, commands: path.commands, points,
      };
    }).filter(path => path.d),
  });
}

type HandleAxis = { axis: 'x' | 'y' | 'radius' | 'angle'; name: string; current: number; min: number; max: number };
const axisLimit = 2 ** 31 - 1;

function handleAxes(definition: GeometryDefinition, handle: Handle, coordinate: Coordinate): HandleAxis[] {
  const keys: [HandleAxis['axis'], string, string, string, number, number][] = handle.kind === 'xy'
    ? [['x','gdRefX','minX','maxX',-axisLimit,axisLimit], ['y','gdRefY','minY','maxY',-axisLimit,axisLimit]]
    : [['radius','gdRefR','minR','maxR',0,axisLimit], ['angle','gdRefAng','minAng','maxAng',0,21_600_000]];
  return keys.flatMap(([axis, reference, minKey, maxKey, fallbackMin, fallbackMax]) => {
    const name = handle.limits[reference];
    if (!name || !definition.adjustments.some(guide => guide.name === name)) return [];
    const min = Math.ceil(handle.limits[minKey] === undefined ? fallbackMin : coordinate(handle.limits[minKey]));
    const max = Math.floor(handle.limits[maxKey] === undefined ? fallbackMax : coordinate(handle.limits[maxKey]));
    return max >= min ? [{ axis, name, min, max, current: coordinate(name) }] : [];
  });
}

export function drawingShapeHandleAxes(geometry: DrawingGeometrySource, width: number, height: number, index: number): HandleAxis[] {
  const definition = geometryDefinition(geometry);
  const handle = definition?.handles[index];
  if (!definition || !handle) return [];
  return handleAxes(definition, handle, coordinateResolver(width, height, definition, geometry.adjustments));
}

export function solveDrawingShapeHandle(geometry: DrawingGeometrySource, width: number, height: number, index: number,
  target: { x: number; y: number }): Record<string, number> {
  const definition = geometryDefinition(geometry);
  const handle = definition?.handles[index];
  if (!definition || !handle || !Number.isFinite(target.x) || !Number.isFinite(target.y)) return {};
  const initial = coordinateResolver(width,height,definition,geometry.adjustments);
  const reference = handleAxes(definition,handle,initial);
  const updated = new Map<string,number>();
  const resolve = () => coordinateResolver(width,height,definition,[
    ...geometry.adjustments, ...[...updated].map(([name,value]) => ({ name, formula: 'val ' + value })),
  ]);
  for (let pass = 0; pass < (reference.length > 1 ? 2 : 1); pass++) for (const axis of handleAxes(definition,handle,resolve())) {
    const { name, min, max, current } = axis;
    const distance = (value: number) => {
      updated.set(name,value);
      const coordinate = resolve();
      const dx = coordinate(handle.position.x) - target.x;
      const dy = coordinate(handle.position.y) - target.y;
      return axis.axis === 'x' ? Math.abs(dx) : axis.axis === 'y' ? Math.abs(dy) : Math.hypot(dx,dy);
    };
    const samples = 16;
    const step = (max-min) / samples;
    let best = Math.max(min, Math.min(max, Math.round(current)));
    let score = distance(best);
    for (let sample = 0; sample <= samples; sample++) {
      const value = Math.round(min + step * sample);
      const next = distance(value);
      if (next < score) { best = value; score = next }
    }
    let left = Math.max(min, best - Math.ceil(step));
    let right = Math.min(max, best + Math.ceil(step));
    while (right - left > 3) {
      const third = Math.floor((right-left) / 3);
      const first = left + third, last = right - third;
      if (distance(first) <= distance(last)) right = last;
      else left = first;
    }
    for (let value = left; value <= right; value++) {
      const next = distance(value);
      if (next < score) { best = value; score = next }
    }
    updated.set(name,best);
  }
  return Object.fromEntries([...updated].filter(([key,value]) => value !== initial(key)));
}

export const drawingTextWarpNames = Object.freeze(['textNoShape', ...Object.keys(textWarpPresets)]);

export function drawingTextWarpPaths(preset: string, adjustments: Guide[], width: number, height: number): string[] {
  const source = Object.hasOwn(textWarpPresets, preset) ? textWarpPresets[preset] : undefined;
  if (!source || !(width > 0 && height > 0)) return [];
  const geometry = resolveDrawingShapeGeometry({ kind: 'text-warp', source, adjustments }, width, height);
  return 'paths' in geometry ? geometry.paths.map(path => path.d) : [];
}
