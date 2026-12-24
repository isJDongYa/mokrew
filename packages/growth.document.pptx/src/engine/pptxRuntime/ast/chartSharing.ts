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
import { optionalField } from '@mokrew/contracts/field-values';
type Chart = {
  type?: string; id?: string; partPath?: string; children?: readonly Chart[]; detachedData?: boolean;
  sourceWorkbook?: { kind?: string; partPath?: string }; embeddedObject?: { sourcePartPath?: string };
};
type Deck = { slides: readonly { id?: string; elements?: readonly Chart[] }[] };
type Owner = { slideId: string; shapeId: string; partPath?: string; kind: string };
const byWorkbook = new WeakMap<object, Map<string, readonly Owner[]>>();

// Ownership follows actual relationships. Equal workbook bytes and matching
// sheet names alone never imply sharing, even after an external round trip.
export function chartSourceOwners(deck: Deck, drawing: Chart): readonly Owner[] {
  const path = drawing.sourceWorkbook?.partPath;
  if (!path || drawing.detachedData || drawing.sourceWorkbook?.kind !== 'embedded') return [];
  let index = byWorkbook.get(deck);
  if (!index) {
    const groups = new Map<string, Owner[]>();
    function add(slideId: string, shapes: readonly Chart[]) {
      for (const item of shapes) {
        if (item.children) add(slideId, item.children);
        const chart = item.type === 'chart' && item.sourceWorkbook?.kind === 'embedded';
        const source = chart ? item.sourceWorkbook?.partPath : item.embeddedObject?.sourcePartPath;
        if (!source || item.detachedData || !item.id) continue;
        const list = groups.get(source) ?? [];
        list.push({ slideId, shapeId: item.id, ...optionalField('partPath', item.partPath), kind: chart ? 'chart' : 'attachment' });
        groups.set(source, list);
      }
    }
    for (const slide of deck.slides) if (slide.id && slide.elements) add(slide.id, slide.elements);
    byWorkbook.set(deck, groups);
    index = groups;
  }
  return index.get(path) ?? [];
}

export function chartSharing(deck: Deck, drawing: Chart) {
  const owners = chartSourceOwners(deck, drawing);
  if (owners.length < 2 || owners.some(owner => owner.kind !== 'chart')) return {};
  return { sharedData: {
    references: owners.length, charts: new Set(owners.map(owner => owner.partPath)).size,
    defaultScope: 'selection', sharedScope: 'shared',
  } };
}
