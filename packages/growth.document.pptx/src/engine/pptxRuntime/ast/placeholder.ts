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
import { itemAt } from '@mokrew/contracts/field-values';
export type PptxPlaceholder = {
  type: string;
  index?: number;
  size?: string;
  orientation?: string;
  extendedType?: 'cameo' | 'unknown';
  extensionIssue?: 'invalid-placeholder-type';
};

export function masterPlaceholderType(type: string) {
  if (type === 'ctrTitle') return 'title';
  return ['obj', 'chart', 'tbl', 'dgm', 'media', 'pic', 'clipArt'].includes(type) ? 'body' : type;
}

// An omitted idx means zero. Slide -> layout uses idx first. Layout -> master
// uses the placeholder role first. Neither step may break ties by drawing order.
export function matchPptxSlot<T>(slot: PptxPlaceholder, shapes: readonly T[],
  describe: (shape: T) => PptxPlaceholder | undefined, layer: 'layout' | 'master') {
  const index = slot.index ?? 0;
  const candidates = shapes.flatMap(shape => {
    const info = describe(shape);
    return info && info.index !== 0xffffffff ? [{ shape, info }] : [];
  });
  const exactIndex = ({ info }: typeof candidates[number]) => (info.index ?? 0) === index;
  const exactType = ({ info }: typeof candidates[number]) => info.type === slot.type;
  const role = masterPlaceholderType(slot.type);
  let matches = candidates.filter(layer === 'layout' ? exactIndex : exactType);
  if (layer === 'master' && !matches.length) matches = candidates.filter(({ info }) => info.type === role);
  if (matches.length > 1) {
    const precise = matches.filter(layer === 'layout' ? exactType : exactIndex);
    if (precise.length) matches = precise;
    else if (layer === 'layout') {
      const compatible = matches.filter(({ info }) => masterPlaceholderType(info.type) === role);
      if (compatible.length) matches = compatible;
    }
  }
  return { shape: matches.length === 1 ? itemAt(matches, 0).shape : undefined,
    ambiguous: matches.length > 1 ? matches.map(match => match.shape) : [] };
}

// Layout inspection and reset must agree in both directions. A unique
// layout match can still have multiple owners on the same slide.
export function pptxLayoutBindings<T>(live: readonly T[], definitions: readonly T[],
  describe: (shape: T) => PptxPlaceholder | undefined) {
  const candidates = live.flatMap(shape => {
    const info = describe(shape);
    return info && info.index !== 0xffffffff ? [{ shape, match: matchPptxSlot(info, definitions, describe, 'layout') }] : [];
  });
  return definitions.flatMap(shape => {
    const info = describe(shape);
    if (!info) return [];
    const owners = candidates.filter(({ match }) => match.shape === shape || match.ambiguous.includes(shape));
    const ambiguous = owners.length > 1 || owners.some(({ match }) => match.ambiguous.length)
      || matchPptxSlot(info, definitions, describe, 'layout').ambiguous.length > 0;
    const bound = ambiguous ? undefined : owners[0]?.shape;
    const slot = bound && describe(bound);
    const compatible = !bound || info.type === 'obj' || !!slot && masterPlaceholderType(slot.type) === masterPlaceholderType(info.type);
    return [{ shape, info, bound, ambiguous, compatible, owners: owners.map(owner => owner.shape) }];
  });
}
