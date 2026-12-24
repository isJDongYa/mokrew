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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
export type FontFields = Record<string, unknown>;
export type FontAsset = { base64: string };
export type OfficeFontPart = { family: string; path: string; style: string; weight: string };
export type OfficeTypography = { families: Map<string, string>; faces: FontFace[]; parts: OfficeFontPart[];
  fontKey?:string; failedFaces?:string[]; embedded: Set<string>; used: Set<string>; availability: Map<string,boolean> };

let wordFontSequence = 0;
const officeSubstitutions = new Map<string, readonly string[]>([
  ['cambria', ['Caladea', 'Liberation Serif', 'Times New Roman', 'serif']],
  ['calibri', ['Carlito', 'Arial', 'Liberation Sans', 'sans-serif']],
  ['aptos', ['Carlito', 'Arial', 'Liberation Sans', 'sans-serif']],
  ['times new roman', ['Liberation Serif', 'Tinos', 'serif']],
  ['arial', ['Liberation Sans', 'Arimo', 'sans-serif']],
  ['consolas', ['Cascadia Mono', 'Menlo', 'Liberation Mono', 'monospace']],
]);
const generics = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy']);
const defaultFamilies = new Map([['roman', 'serif'], ['swiss', 'sans-serif'], ['modern', 'monospace'],
  ['script', 'cursive'], ['decorative', 'fantasy']]);

export function officeFontList(names: readonly string[]): string {
  return [...new Set(names.filter(name => name && !/[\u0000-\u001f\u007f]/u.test(name)))]
    .map(name => generics.has(name) ? name : JSON.stringify(name)).join(', ');
}

export function officeFontFamily(name: string, typography?: OfficeTypography): string {
  const key = name.toLowerCase();
  return typography?.families.get(key) ?? officeFontList([name, ...(officeSubstitutions.get(key) ?? [])]);
}

export const officeFontSubstitutes = (name: string): readonly string[] => officeSubstitutions.get(name.toLowerCase()) ?? [];
export const isGenericOfficeFont = (name: string): boolean => generics.has(name.toLowerCase());

export async function loadOfficeFace(part: OfficeFontPart, read: (resource: string) => Promise<FontAsset>): Promise<FontFace> {
  const asset = await read(part.path);
  const bytes = decodeBase64(asset.base64);
  return new FontFace(part.family, bytes, { style: part.style, weight: part.weight }).load();
}

export async function readOfficeTypography(fonts: readonly FontFields[], read: (resource: string) => Promise<FontAsset>,
  documentKind: 'Word' | 'Slide'): Promise<OfficeTypography> {
  const failedFaces:string[]=[];
  const families = new Map<string, string>();
  const loaded = await Promise.all(fonts.map(async font => {
    if (typeof font.name !== 'string' || !font.name) return undefined;
    const key = font.name.toLowerCase();
    const family = 'mokrew ' + documentKind + ' Font ' + ++wordFontSequence;
    const variants = isList(font.embeddings) ? font.embeddings : [];
    const faces = await Promise.all(variants.map(async variant => {
      if (!isObject(variant) || typeof variant.partPath !== 'string') return undefined;
      const style = String(variant.style ?? 'regular').toLowerCase();
      const part = { family, path: variant.partPath, style: style.includes('italic') ? 'italic' : 'normal',
        weight: style.includes('bold') ? 'bold' : 'normal' };
      try {
        return { part, face: await loadOfficeFace(part, read) };
      } catch {
        if(documentKind==='Word')failedFaces.push(String(font.name)+' ('+style+')');
        // Other variants, installed faces and the document's alternate family can still be used.
        return undefined;
      }
    }));
    const available = faces.filter((result): result is NonNullable<typeof result> => result !== undefined);
    const category = font.pitch === 'fixed' ? 'monospace' : defaultFamilies.get(String(font.family ?? ''));
    const css = officeFontList([
      ...(available.length ? [family] : []), font.name,
      ...(typeof font.alternateName === 'string' ? [font.alternateName] : []),
      ...(officeSubstitutions.get(key) ?? (category ? [category] : [])),
    ]);
    return { key, css, available };
  }));
  const faces: FontFace[] = [];
  const parts: OfficeFontPart[] = [];
  const embedded = new Set<string>();
  for (const font of loaded) if (font) {
    families.set(font.key, font.css);
    if (font.available.length) embedded.add(font.key);
    for (const { part, face } of font.available) { parts.push(part); faces.push(face) }
  }
  return { families, faces, parts, embedded, used: new Set<string>(), availability: new Map<string, boolean>(), ...(failedFaces.length?{failedFaces}:{}) };
}

export function officeFontAvailable(name: string, availability: Map<string,boolean>): boolean {
  const key = name.toLowerCase().trim();
  if (!key) return false;
  if (generics.has(key)) return true;
  const cached = availability.get(key);
  if (cached !== undefined) return cached;
  const canvas = document.createElement('canvas').getContext('2d');
  if (!canvas) return true;
  const sample='TszWi1 m——Å 北河あいう الجسر';
  const fallbacks=['monospace','serif','sans-serif'];
  const metric = (family: string) => {
    canvas.font = '48px ' + family;
    const m = canvas.measureText(sample);
    return [m.width,m.actualBoundingBoxLeft,m.actualBoundingBoxRight,m.actualBoundingBoxAscent,m.actualBoundingBoxDescent].join(',');
  };
  const installed = fallbacks.some(fallback => metric(officeFontList([name,fallback])) !== metric(fallback));
  availability.set(key,installed);
  return installed;
}
