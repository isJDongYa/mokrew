/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { Vector3 } from './pdfModelGeometry.js';
import { dot3, subtract3, unit3 } from './pdfModelCrossSections.js';

type DistantLight = { color: Vector3; direction?: Vector3 };
type Lighting = { lights: DistantLight[]; ambient?: Vector3 };

// ISO 32000-1 Table 310 and ISO 32000-2 Table 321. An omitted direction
// denotes the directional light attached to the camera.
const schemes = new Map<string, Lighting>([
  ['Headlamp', { lights: [{color: [.8, .8, .9]}], ambient: [.1, .1, .1] }],
  ['CAD', { lights: [
    {color: [.72, .72, .81]},
    {color: [.2, .2, .2], direction: [-2, -1.5, -.5]},
    {color: [.32, .32, .32], direction: [2, 1.1, -2.5]},
    {color: [.36, .36, .36], direction: [.04, .01, 2]},
  ] }],
  ['White', { lights: [
    {color: [.38, .38, .45], direction: [-2, -1.5, -.5]},
    {color: [.6, .6, .67], direction: [2, 1.1, -2.5]},
    {color: [.5, .5, .57], direction: [-.5, 0, 2]},
  ] }],
  ['Day', { lights: [
    {color: [.5, .5, .5], direction: [-2, -1.5, -5]},
    {color: [.8, .8, .9], direction: [2, 1.1, -2.5]},
    {color: [.9, .9, .9], direction: [.02, .01, 2]},
  ] }],
  ['Night', { lights: [
    {color: [1, .75, .39], direction: [-2, -1.5, -.5]},
    {color: [.31, .47, .55], direction: [2, 1.1, -2.5]},
    {color: [.5, .5, 1], direction: [0, 0, 2]},
  ] }],
]);

export function pdfStaticModelLighting(style: string | undefined, worldToView: (point: Vector3) => Vector3) {
  const scheme = style && schemes.get(style);
  if (!scheme) return;
  const origin = worldToView([0, 0, 0]);
  const lights = scheme.lights.map(({color, direction}):{color:Vector3;ray:Vector3|undefined|null} => ({
    color,
    ray: direction ? unit3(subtract3(worldToView(direction), origin)) : [0, 0, 1],
  }));
  return (normal: Vector3, material: Vector3): Vector3 => {
    const unit = unit3(normal);
    const facing:Vector3|undefined|null = unit && (unit[2] > 0 ? [-unit[0], -unit[1], -unit[2]] : unit);
    const color:Vector3 = scheme.ambient ? [...scheme.ambient] : [0,0,0];
    if (facing) for (const {color: light, ray} of lights) {
      if (!ray) continue;
      const incidence = Math.max(0, -dot3(facing, ray));
      for (const axis of [0, 1, 2] as const) color[axis] += light[axis] * incidence;
    }
    return [material[0] * color[0], material[1] * color[1], material[2] * color[2]];
  };
}
