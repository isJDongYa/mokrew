import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxParseFailure } from './diagnostics.js';

type MarkupName = { qualifiedName: string; namespaceUri: string; localName: string };
type MarkupNode = {
  kind: string; name: MarkupName; attributes: { name: MarkupName }[]; children: MarkupNode[];
};
type Location = { start: number; end: number };
const understoodNamespaces: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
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
export type PptxOpaqueMarkup = Readonly<{
  kind: 'unsupported-element' | 'unsupported-attribute' | 'inactive-compatibility-branch';
  partPath: string;
  name: string;
  namespaceUri: string;
  characterStart: number;
  characterEnd: number;
}>;

export function readPptxMarkupPart(entries: ReadonlyMap<string, Uint8Array>, partPath: string,
  preserve?: (record: PptxOpaqueMarkup) => void) {
  const locations = new WeakMap<MarkupNode, Location>();
  const bytes = entries.get(partPath);
  try {
    if (!bytes) throw new Error(`PPTX markup part is missing: ${partPath}`);
    const raw = decodeOoxmlXmlSource(bytes);
    const document = parseOoxmlXml(raw, partPath, { locations });
    function preserveAt(kind: PptxOpaqueMarkup['kind'], node: MarkupNode, name = node.name): void {
      const range = locations.get(node);
      if (!range) return;
      preserve?.(Object.freeze({
        kind, partPath, name: name.qualifiedName, namespaceUri: name.namespaceUri,
        characterStart: range.start, characterEnd: range.end,
      }));
    }
    return processPptxMarkup(document, partPath, {
      onScope(node: MarkupNode) {
        if (node.name.namespaceUri && !understoodNamespaces.has(node.name.namespaceUri)) {
          preserveAt('unsupported-element', node);
        }
      },
      onUnknown(kind: string, name: MarkupName, node: MarkupNode) {
        if (kind === 'attribute') preserveAt('unsupported-attribute', node, name);
      },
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
        for (const { name } of original.attributes) {
          if (!projected.attributes.some(attribute => attribute.name.qualifiedName === name.qualifiedName)) {
            preserveAt('unsupported-attribute', original, name);
          }
        }
      },
      onAlternate(branches: { selected: number | 'fallback' | null }, node: MarkupNode) {
        let choice = 0;
        for (const child of node.children) {
          if (child.kind !== 'element' || child.name.namespaceUri !== OOXML_NAMESPACE.markupCompatibility) continue;
          if (child.name.localName === 'Choice' && branches.selected !== choice++) {
            preserveAt('inactive-compatibility-branch', child);
          }
          if (child.name.localName === 'Fallback' && branches.selected !== 'fallback') {
            preserveAt('inactive-compatibility-branch', child);
          }
        }
      },
    }, locations);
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
