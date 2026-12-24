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
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, parseOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxTypefaceAttribute, pptxTypefacePart, pptxTypefaceRoot, type PptxTypefaceElement } from '../ast/typefaces.js';

// Collect names from the original syntax (including inactive branches).
// Retain only the small ordered lists, never whole slide XML trees.
export function pptxPartTypefaces(document: ReturnType<typeof parseOoxmlXml>): readonly string[] {
  const root = childOoxmlElements(document, undefined, undefined)[0];
  if (!pptxTypefaceRoot(root)) return [];
  const local = new Set<string>();
  visitOoxmlElements(document, (node: PptxTypefaceElement) => {
    const face = pptxTypefaceAttribute(node)?.value;
    if (face) local.add(face);
  });
  return Object.freeze([...local]);
}

export function capturePptxTypefaces(entries: ReadonlyMap<string, Uint8Array>,
  parts: readonly { readonly partPath: string; readonly contentType?: string }[],
  known: ReadonlyMap<string, readonly string[]> = new Map<string, readonly string[]>()) {
  const families = new Set<string>();
  const byPart: Record<string,readonly string[]> = {};
  for (const { partPath, contentType } of parts) {
    if (!pptxTypefacePart(partPath, contentType)) continue;
    let local = known.get(partPath);
    if (!local) {
      const source = readArchiveText(entries, partPath);
      if (!/\btypeface\s*=/u.test(source)) continue;
      local = pptxPartTypefaces(parseOoxmlXml(source, partPath));
    }
    if (local.length) byPart[partPath] = local;
    for (const face of local) families.add(face);
  }
  return { authoredTypefaces:Object.freeze([...families]), typefacesByPart:Object.freeze(byPart) };
}
