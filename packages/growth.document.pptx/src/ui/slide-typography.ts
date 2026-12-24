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
import { isGenericOfficeFont, officeFontAvailable, officeFontList, officeFontSubstitutes, readOfficeTypography } from '@mokrew/document/ui/office-typography';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import { object } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

export type SlideTypography = OfficeTypography & { substitutions: Map<string,string> };

export async function readSlideTypography(fonts: readonly Fields[], read: (resource: string) => Promise<{ base64: string }>): Promise<SlideTypography> {
  const normalized = fonts.map(font => ({
    name: font.typeface,
    embeddings: Object.entries(object(font.variants)).flatMap(([style, value]) => {
      const variant = object(value);
      return typeof variant.resourceId === 'string' ? [{ style, partPath: variant.resourceId }] : [];
    }),
  }));
  return { ...await readOfficeTypography(normalized,read,'Slide'), substitutions: new Map<string, string>() };
}

const substitutions=new WeakMap<HTMLElement,SlideTypography>();

export function refreshSlideFonts(root:HTMLElement) {
  for (const run of root.querySelectorAll<HTMLElement>('[data-slide-font-missing]')) {
    const name=run.dataset.slideFontMissing;
    const typography=substitutions.get(run);
    if (!name || !typography) continue;
    typography.availability.delete(name.trim().toLowerCase());
    if (!officeFontAvailable(name,typography.availability)) continue;
    typography.substitutions.delete(name);
    delete run.dataset.slideFontMissing;
    delete run.dataset.slideFontSubstitute;
    substitutions.delete(run);
    paintSlideTypeface(run,name,typography);
  }
}

export function paintSlideTypeface(element: HTMLElement, name: string, typography?: SlideTypography): void {
  if (!typography || isGenericOfficeFont(name)) { element.style.fontFamily = officeFontList([name]); return }
  const key = name.toLowerCase().trim();
  if (typography.embedded.has(key)) {
    element.style.fontFamily = typography.families.get(key) ?? officeFontList([name]);
    element.dataset.slideFontEmbedded = name;
    return;
  }
  if (officeFontAvailable(name,typography.availability)) {
    element.style.fontFamily = officeFontList([name,'sans-serif']);
    return;
  }
  const substitute = officeFontSubstitutes(name).find(candidate => officeFontAvailable(candidate,typography.availability)) ?? 'sans-serif';
  typography.substitutions.set(name,substitute);
  substitutions.set(element,typography);
  element.style.fontFamily = officeFontList([substitute,'sans-serif']);
  element.dataset.slideFontMissing = name;
  element.dataset.slideFontSubstitute = substitute;
}
