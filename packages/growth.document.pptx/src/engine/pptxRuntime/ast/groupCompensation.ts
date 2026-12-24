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
type Extent = { readonly width: number; readonly height: number };
type Drawing = {
  readonly type?: string;
  readonly rotation?: number;
  readonly text?: string;
  readonly placeholder?: unknown;
  readonly fill?: { readonly kind?: string };
  readonly line?: { readonly width?: number; readonly kind?: string; readonly fill?: { readonly kind?: string } } | null;
  readonly effects?: readonly unknown[];
  readonly appearance3d?: unknown;
};

export function pptxGroupCompensationReason(group: { readonly bounds?: Extent; readonly childBounds?: Extent }, child: Drawing) {
  const { bounds, childBounds } = group;
  if (!bounds?.width || !bounds.height || !childBounds?.width || !childBounds.height) return;
  const sx = bounds.width / childBounds.width, sy = bounds.height / childBounds.height;
  const angle = (child.rotation ?? 0) * Math.PI / 180;
  const cos = Math.cos(angle), sin = Math.sin(angle);
  const ax = sx * cos, ay = sy * sin, bx = -sx * sin, by = sy * cos;
  const dot = (ax * bx + ay * by) / (Math.hypot(ax, ay) * Math.hypot(bx, by));
  if (Math.abs(dot) > 1e-7) return 'shear';
  // Merely moving a drawing's corners does not preserve the physical scale of
  // its text, line weight, effects, or a graphic frame's layout.
  if (sx === 1 && sy === 1 || child.type === 'group') return;
  if (child.text || child.placeholder || child.effects?.length || child.appearance3d || child.line
    && child.line.kind !== 'none' && child.line.fill?.kind !== 'none') return 'scaled-content';
  if (child.fill?.kind && !['none', 'solid'].includes(child.fill.kind)) return 'scaled-content';
  if (child.type !== 'shape' && child.type !== 'image') return 'scaled-content';
  return undefined;
}
