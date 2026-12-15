import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { capturePptxOpaqueMarkup, inactivePptxBranches, type PptxOpaqueMarkup } from '../ast/opaqueMarkup.js';
export type { PptxOpaqueMarkup } from '../ast/opaqueMarkup.js';
import { pptxParseFailure } from './diagnostics.js';

type MarkupName = { qualifiedName: string; namespaceUri: string; localName: string };
type MarkupNode = {
  kind: string; name: MarkupName; attributes: { name: MarkupName }[]; children: MarkupNode[];
};
type Location = { start: number; end: number };
const nativeTimelines = new WeakMap<MarkupNode, MarkupNode>();
const nativeTextBodies = new WeakMap<MarkupNode, MarkupNode>();
const nativeSlideRoots = new WeakMap<MarkupNode, MarkupNode>();
const nativePictureElements = new WeakMap<MarkupNode, MarkupNode>();
const nativeDrawing3d = new WeakMap<MarkupNode, MarkupNode>();
const pictureElements = new Set(['blip', 'alphaModFix', 'lum', 'clrChange', 'clrRepl', 'duotone', 'grayscl', 'biLevel', 'hsl', 'tint', 'fillOverlay']);
const pictureFillNamespaces = new Set<string>([OOXML_NAMESPACE.presentationml, OOXML_NAMESPACE.strictPresentationml]);

export function sourcePptxPictureMarkup(projected: MarkupNode): MarkupNode {
  return nativePictureElements.get(projected) ?? projected;
}

export function sourcePptxDrawing3dMarkup(projected: MarkupNode): MarkupNode {
  return nativeDrawing3d.get(projected) ?? projected;
}

export function sourcePptxSlideMarkup(projected: MarkupNode): MarkupNode {
  return nativeSlideRoots.get(projected) ?? projected;
}

export function sourcePptxTextMarkup(projected: MarkupNode): MarkupNode {
  return nativeTextBodies.get(projected) ?? projected;
}


export function sourcePptxTimingMarkup(projected: MarkupNode): MarkupNode {
  return nativeTimelines.get(projected) ?? projected;
}
export function readPptxMarkupPart(entries: ReadonlyMap<string, Uint8Array>, partPath: string,
  preserve?: (record: PptxOpaqueMarkup) => void) {
  const locations = new WeakMap<MarkupNode, Location>();
  const bytes = entries.get(partPath);
  try {
    if (!bytes) throw new Error(`PPTX markup part is missing: ${partPath}`);
    const raw = decodeOoxmlXmlSource(bytes);
    const attributeLocations = new WeakMap();
    const inactive = new WeakSet<MarkupNode>();
    const document = parseOoxmlXml(raw, partPath, { locations, ...(preserve ? { attributeLocations } : {}) });
    const projected = processPptxMarkup(document, partPath, {
      onElement(original: MarkupNode, projected: MarkupNode) {
        if (['scene3d', 'sp3d'].includes(original.name.localName)
          && (original.name.namespaceUri === OOXML_NAMESPACE.drawingml || original.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml)) {
          nativeDrawing3d.set(projected, original);
        }
        if ((pictureElements.has(original.name.localName) && (original.name.namespaceUri === OOXML_NAMESPACE.drawingml
          || original.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml))
          || (original.name.localName === 'blipFill' && pictureFillNamespaces.has(original.name.namespaceUri))) {
          nativePictureElements.set(projected, original);
        }
        if (original.name.localName === 'sld'
          && (original.name.namespaceUri === OOXML_NAMESPACE.presentationml
            || original.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml)) {
          nativeSlideRoots.set(projected, original);
        }
        if (original.name.localName === 'timing'
          && (original.name.namespaceUri === OOXML_NAMESPACE.presentationml
            || original.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml)) {
          nativeTimelines.set(projected, original);
        }
        if (original.name.localName === 'txBody'
          && (original.name.namespaceUri === OOXML_NAMESPACE.presentationml
            || original.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml)) {
          nativeTextBodies.set(projected, original);
        }
      },
      onAlternate: inactivePptxBranches(inactive),
    }, locations);
    if (preserve) capturePptxOpaqueMarkup(document, raw, partPath, locations, attributeLocations, inactive, preserve);
    return projected;
  } catch (cause) {
    throw pptxParseFailure('invalid-markup', cause, { partPath });
  }
}

export function processPptxMarkup(document: Parameters<typeof processMarkupCompatibility>[0], partPath: string,
  options = {}, locations?: WeakMap<MarkupNode, Location>) {
  let visited: MarkupNode | undefined;
  try {
    return processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES, {
      ...options,
      onScope(node: MarkupNode, scope: ReadonlyMap<string, string>) {
        visited = node;
        (options as { onScope?: (node: MarkupNode, scope: ReadonlyMap<string, string>) => void }).onScope?.(node, scope);
      },
    });
  } catch (cause) {
    const code = cause instanceof Error && cause.message.startsWith('MCE MustUnderstand')
      ? 'unavailable-markup-namespace' : 'invalid-markup';
    throw pptxParseFailure(code, cause, {
      partPath,
      ...(visited && locations?.has(visited) ? { characterStart: locations.get(visited)!.start } : {}),
    });
  }
}
