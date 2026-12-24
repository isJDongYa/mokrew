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
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { capturePptxOpaqueMarkup, inactivePptxBranches, needsPptxAttributeLocations, type PptxOpaqueMarkup, type MarkupAttribute, type AttributeRange } from '../ast/opaqueMarkup.js';
export type { PptxOpaqueMarkup } from '../ast/opaqueMarkup.js';
import { matchedAlternative,type ChoiceInfo } from '../ast/slideAlternatives.js';
import type { DrawingNode } from '../ast/drawingExtensions.js';
import { nativeMarkupSites } from './nativeMarkupSites.js';
import { pptxParseFailure } from './diagnostics.js';

type MarkupNode = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Location = { start: number; end: number };
const nativeTimelines = new WeakMap<MarkupNode, MarkupNode>();
const nativeTextBodies = new WeakMap<MarkupNode, MarkupNode>();
const nativeSlideRoots = new WeakMap<MarkupNode, MarkupNode>();
const nativePictureElements = new WeakMap<MarkupNode, MarkupNode>();
const nativeAlternative=new WeakMap<MarkupNode, DrawingNode>();
export const sourcePptxAlternative=(shape:MarkupNode)=>nativeAlternative.get(shape);
const nativeDrawing3d = new WeakMap<MarkupNode, MarkupNode>();
const pictureElements = new Set(['graphicData', 'blip', 'hlinkClick', 'hlinkHover', 'alphaModFix', 'lum', 'clrChange', 'clrRepl', 'duotone', 'grayscl', 'biLevel', 'hsl', 'tint', 'fillOverlay']);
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
// A read-only validation pass can inspect the source tree directly if no
// compatibility directive exists at any depth. Check expanded names, including
// attributes and default-namespace elements. For directive-free parts the
// semantic tree is the source tree, so the source accessors above need no map.
export function hasPptxCompatibilityMarkup(parent: { children: import('@mokrew/document/opc/ooxml/index').OoxmlXmlNode[] }): boolean {
  const namespace = OOXML_NAMESPACE.markupCompatibility;
  for (const child of parent.children) {
    if (child.kind !== 'element') continue;
    if (child.name.namespaceUri === namespace) return true;
    for (const attr of child.attributes) if (attr.name.namespaceUri === namespace) return true;
    if (hasPptxCompatibilityMarkup(child)) return true;
  }
  return false;
}

export function readPptxMarkupPart(entries: ReadonlyMap<string, Uint8Array>, partPath: string,
  preserve?: (record: PptxOpaqueMarkup) => void,
  inspectRaw?: (document: ReturnType<typeof parseOoxmlXml>, raw: string) => void) {
  const locations = new WeakMap<MarkupNode, Location>();
  const bytes = entries.get(partPath);
  try {
    if (!bytes) throw new Error(`PPTX markup part is missing: ${partPath}`);
    const raw = decodeOoxmlXmlSource(bytes);
    const attributeLocations = new WeakMap<MarkupAttribute, AttributeRange>();
    const inactive = new WeakSet<MarkupNode>();
    const choices = new WeakMap<MarkupNode, ChoiceInfo>();
    const saveInactive=inactivePptxBranches(inactive);
    const alternatives=new WeakMap<MarkupNode,DrawingNode>();
    const document = parseOoxmlXml(raw, partPath, {
      locations, ...(preserve ? { attributeLocations, attributeLocationsForElement: needsPptxAttributeLocations } : {}),
    });
    inspectRaw?.(document, raw);
    const projected = !hasPptxCompatibilityMarkup(document as Parameters<typeof hasPptxCompatibilityMarkup>[0]) ? document : processPptxMarkup(document, partPath, {
      onElement(original: MarkupNode, projected: MarkupNode) {
        const selected=alternatives.get(original);
        if(selected)nativeAlternative.set(projected,selected);
        if (['scene3d', 'sp3d'].includes(original.name.localName)
          && (original.name.namespaceUri === OOXML_NAMESPACE.drawingml || original.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml)) {
          nativeDrawing3d.set(projected, original);
        }
        if ((pictureElements.has(original.name.localName) && (original.name.namespaceUri === OOXML_NAMESPACE.drawingml
          || original.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml))
          || (original.name.localName === 'pic' && (original.name.namespaceUri === OOXML_NAMESPACE.picture || original.name.namespaceUri === OOXML_NAMESPACE.strictPicture))
          || (['spTree', 'blipFill', 'cNvPr', 'ph', 'nvPr', 'spPr', 'cNvPicPr', 'cNvCxnSpPr', 'cNvGrpSpPr'].includes(original.name.localName) && pictureFillNamespaces.has(original.name.namespaceUri))) {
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
      onAlternate(info:ChoiceInfo,original:MarkupNode) {
        if (preserve) choices.set(original, info);
        saveInactive(info,original);
        const match=matchedAlternative(info,original as DrawingNode);
        if(match)alternatives.set(match.picture,match.selected);
      },
    }, locations);
    if (preserve) {
      // Keep the original node bindings local to this parse. Files without
      // opaque records require no additional element walk.
      let sites: ReturnType<typeof nativeMarkupSites> | undefined;
      capturePptxOpaqueMarkup(document as Parameters<typeof capturePptxOpaqueMarkup>[0], raw, partPath, locations, attributeLocations, inactive, preserve,
        node => (sites ??= nativeMarkupSites(document as Parameters<typeof nativeMarkupSites>[0], choices)).get(node));
    }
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
      ...(visited && locations?.has(visited) ? { characterStart: locations.get(visited)?.start } : {}),
    });
  }
}
