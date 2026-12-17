// ISO/IEC 29500-1:2026 OfficeOpenXML-DrawingMLGeometries.zip, presetShapeDefinitions.xml, line 18709.
// SHA-256 a546e36a44aa44cfdde6cd9d28380081bb232505490c98d21fa39bb193051843
// Keep the 2016 ECMA table unchanged. Only the newer attachment defines the single upward arrow.
import type { GeometryDefinition } from './shape-geometry-core.js';

export const upArrow: GeometryDefinition = {
  adjustments: [{ name: 'adj1', formula: 'val 50000' }, { name: 'adj2', formula: 'val 50000' }],
  guides: [
    { name: 'maxAdj2', formula: '*/ 100000 h ss' },
    { name: 'a1', formula: 'pin 0 adj1 100000' },
    { name: 'a2', formula: 'pin 0 adj2 maxAdj2' },
    { name: 'dy2', formula: '*/ ss a2 100000' },
    { name: 'y2', formula: '+- t dy2 0' },
    { name: 'dx1', formula: '*/ w a1 200000' },
    { name: 'x1', formula: '+- hc 0 dx1' },
    { name: 'x2', formula: '+- hc dx1 0' },
    { name: 'dy1', formula: '*/ x1 dy2 wd2' },
    { name: 'y1', formula: '+- y2 0 dy1' },
  ],
  handles: [
    { kind: 'xy', position: { x: 'x1', y: 'b' }, limits: { gdRefX: 'adj1', minX: '0', maxX: '100000' } },
    { kind: 'xy', position: { x: 'l', y: 'y2' }, limits: { gdRefY: 'adj2', minY: '0', maxY: 'maxAdj2' } },
  ],
  connections: [
    { angle: '3cd4', position: { x: 'hc', y: 't' } }, { angle: 'cd2', position: { x: 'l', y: 'y2' } },
    { angle: 'cd4', position: { x: 'hc', y: 'b' } }, { angle: '0', position: { x: 'r', y: 'y2' } },
  ],
  textRectangle: { l: 'x1', t: 'y1', r: 'x2', b: 'b' },
  paths: [{ commands: [
    { kind: 'moveTo', points: [{ x: 'l', y: 'y2' }] },
    { kind: 'lnTo', points: [{ x: 'hc', y: 't' }] },
    { kind: 'lnTo', points: [{ x: 'r', y: 'y2' }] },
    { kind: 'lnTo', points: [{ x: 'x2', y: 'y2' }] },
    { kind: 'lnTo', points: [{ x: 'x2', y: 'b' }] },
    { kind: 'lnTo', points: [{ x: 'x1', y: 'b' }] },
    { kind: 'lnTo', points: [{ x: 'x1', y: 'y2' }] },
    { kind: 'close', points: [] },
  ] }],
};
