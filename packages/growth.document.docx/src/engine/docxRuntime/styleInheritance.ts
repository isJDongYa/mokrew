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
type StyleBase = { type: string|undefined; basedOn?: string };

export function effectiveWordStyleParent(styles: ReadonlyMap<string, StyleBase>, id: string): string | undefined {
  const style = styles.get(id);
  if (!style?.basedOn || styles.get(style.basedOn)?.type !== style.type || style.type === 'numbering') return;
  return style.basedOn;
}

export function wordStyleInheritanceCycles(styles: ReadonlyMap<string, StyleBase>): string[][] {
  const complete = new Set<string>();
  const cycles: string[][] = [];
  for (const id of styles.keys()) {
    let cursor: string | undefined = id;
    const chain: string[] = [];
    const index = new Map<string, number>();
    while (cursor !== undefined && !complete.has(cursor)) {
      const previous = index.get(cursor);
      if (previous !== undefined) {
        const cycle = chain.slice(previous);
        const first = cycle.indexOf(itemAt([...cycle].sort(), 0));
        cycles.push([...cycle.slice(first), ...cycle.slice(0, first)]);
        break;
      }
      index.set(cursor, chain.length);
      chain.push(cursor);
      cursor = effectiveWordStyleParent(styles, cursor);
    }
    for (const id of chain) complete.add(id);
  }
  return cycles.sort((a, b) => itemAt(a, 0).localeCompare(itemAt(b, 0)));
}
