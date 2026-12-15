import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, parseOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxTypefaceAttribute, pptxTypefacePart, pptxTypefaceRoot, type PptxTypefaceElement } from '../ast/typefaces.js';

export function capturePptxTypefaces(entries: ReadonlyMap<string, Uint8Array>,
  parts: readonly { readonly partPath: string; readonly contentType?: string }[]) {
  const families = new Set<string>();
  const byPart: Record<string,readonly string[]> = {};
  for (const { partPath, contentType } of parts) {
    if (!pptxTypefacePart(partPath, contentType)) continue;
    const source = readArchiveText(entries, partPath);
    if (!/\btypeface\s*=/u.test(source)) continue;
    const document = parseOoxmlXml(source, partPath);
    const root = childOoxmlElements(document, undefined, undefined)[0];
    if (!pptxTypefaceRoot(root)) continue;
    const local = new Set<string>();
    visitOoxmlElements(document, (node: PptxTypefaceElement) => {
      const face = pptxTypefaceAttribute(node)?.value;
      if (face) { families.add(face); local.add(face) }
    });
    if (local.size) byPart[partPath]=Object.freeze([...local]);
  }
  return { authoredTypefaces:Object.freeze([...families]), typefacesByPart:Object.freeze(byPart) };
}
