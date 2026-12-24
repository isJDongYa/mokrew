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
import { isList } from '@mokrew/contracts/field-values';
// Keep presenter, local video export and AST queries in the same order.
// Explicit custom lists retain every declared occurrence, including hidden
// members. A range or ordinary playback suppresses hidden pages.
type ShowSlide = { readonly id?: unknown; readonly hidden?: unknown };
type Show = { readonly id?: unknown; readonly slideIds?: unknown };
type Selection = { readonly kind?: unknown; readonly id?: unknown; readonly start?: unknown; readonly end?: unknown };

export function pptxShowOrder<T extends ShowSlide>(
  slides: readonly T[], shows: readonly Show[], selection: Selection,
  show: 'beginning' | 'current' | readonly string[] = 'beginning', current = -1,
): T[] {
  const explicit = show === 'beginning' && selection.kind === 'customShow'
    ? shows.find(item => item.id === selection.id)?.slideIds : show;
  if (isList(explicit)) {
    const index = new Map(slides.map(slide => [slide.id, slide]));
    return explicit.flatMap(id => {
      const item = index.get(id);
      return item ? [item] : [];
    });
  }
  // A stale reference must never silently turn into "play the entire deck".
  if (show === 'beginning' && selection.kind === 'customShow') return [];
  return slides.filter((slide, index) => {
    if (show === 'current' && index === current) return true;
    if (slide.hidden === true) return false;
    return show !== 'beginning' || selection.kind !== 'range'
      || index + 1 >= Number(selection.start) && index + 1 <= Number(selection.end);
  });
}
