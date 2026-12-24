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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../ast/wordNodes.js';
import { tableBandSize, tableSelectors } from '../parser/word.part02.js';
import { directWordChild, isWord } from '../parser/word.part04.js';

type Look = {horizontalBanding?:boolean; verticalBanding?:boolean};
const axes = [
  ['horizontalBanding', 'tblStyleRowBandSize', 'band1Horz', 'band2Horz'],
  ['verticalBanding', 'tblStyleColBandSize', 'band1Vert', 'band2Vert'],
] as const;

// An explicit selection may make the implicit period portable, but only on
// an exclusive style. The editor checks ownership before applying the plan.
// Test for a declaration, not a positive value: zero is an authored opt-out.
export function bandDefaults(look:Look|undefined, properties:Element|undefined) {
  const requested = axes.filter(([key,field]) => look?.[key] && !directWordChild(properties,field));
  if (!requested.length) return;
  return (styles:readonly Element[]) => {
    const conditions = new Set<string>();
    for (const style of styles) {
      for (const child of childOoxmlElements(style)) {
        if (isWord(child,'tblStylePr'))
          conditions.add(getOoxmlAttribute(child,child.name.namespaceUri,'type') ?? '');
      }
    }
    return requested.flatMap(([,field,odd,even]) => {
      if (!conditions.has(odd) && !conditions.has(even)) return [];
      if (styles.some(style => directWordChild(directWordChild(style,'tblPr'),field))) return [];
      return [{field,period:'1'}];
    });
  };
}

// Emit positional stripe selectors only for a declared, positive period.
// The normal cascade for rendering unchanged tables is deliberately separate.
export function selectorBands(properties:Element|undefined, styles:readonly Element[]) {
  return axes.map(([,field]) => {
    const source = directWordChild(properties,field) ? properties
      : styles.map(style => directWordChild(style,'tblPr')).find(props => directWordChild(props,field));
    return source && tableBandSize(source,field)!==undefined;
  });
}

// A new stripe sequence must include the unchanged prefix, but no unrelated
// header or corner flags should appear solely because another member moved.
export function needsStripePrefix(mask:string) {
  return tableSelectors.some(([,key],i) => key.startsWith('band') && mask[i]==='1');
}
