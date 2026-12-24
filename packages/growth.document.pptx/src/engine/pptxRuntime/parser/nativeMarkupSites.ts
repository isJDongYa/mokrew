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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { unregisteredDrawingPayloads } from '../ast/drawingExtensionPayload.js';
import { modelSites } from './model3d.js';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxOfficeMathRoot } from './mathMarkup.js';
import type { PptxMarkupSite } from '../ast/opaqueMarkup.js';
import { isGeneratedTimingCarrier } from '../ast/timingCarrier.js';
import { drawingPartSites } from '../ast/drawingContent.js';
import { directShapeIdentity, shapeIdentity } from '../presentation/editorXmlSupport.js';
import { pairedModelBranch, matchedAlternative, parsePptxZoom, type ChoiceInfo } from '../ast/slideAlternatives.js';
import { pptxTransitionSlots } from '../ast/transitionMarkup.js';
import { extensionSites, type DrawingNode as Node } from '../ast/drawingExtensions.js';
import { drawingMarker } from '../presentation/drawingCreationId.js';
import { readPptxTableTrack } from '../presentation/tableTracks.js';

const presentation = new Set([ns.presentationml, ns.strictPresentationml]);
const drawing = new Set([ns.drawingml, ns.strictDrawingml]);
const supported: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
const mc = ns.markupCompatibility;
const elements = (node: Node): Node[] => childOoxmlElements(node) as Node[];

// The editor and compiler must agree about which original nodes the native
// writers own. Resolve the exact XML nodes while the reader still has them.
export function nativeMarkupSites(document: { children: Node[] }, choices: WeakMap<Node, ChoiceInfo>) {
  const root = document.children.find(node => node.kind === 'element');
  const result = new WeakMap<object, PptxMarkupSite>();
  const writable = { nativeWriter: true } as const;
  function own(node?: object) {
    if (node) result.set(node, writable);
  }
  function native(node: Node, extra?: (node: Node) => boolean, extensions?: ReadonlySet<object>): boolean {
    function check(current: Node, shape: Node, parent?: Node): boolean {
      if (!supported.has(current.name.namespaceUri) && !extra?.(current)) return false;
      if ((presentation as ReadonlySet<string>).has(current.name.namespaceUri) && ['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(current.name.localName))
        shape = current;
      if (parent && current.name.localName === 'extLst') {
        for (const child of unregisteredDrawingPayloads(shape, parent, current))
          if (!extensions?.has(child)) return false;
      }
      return current.attributes.every(attr => !attr.name.namespaceUri || supported.has(attr.name.namespaceUri))
        && elements(current).every(child => check(child, shape, current));
    }
    return check(node, node);
  }
  if (!root) return result;
  const p = root.name.namespaceUri;
  const a = p === ns.presentationml ? ns.drawingml : ns.strictDrawingml;
  const transitions = new WeakSet<Node>((presentation as ReadonlySet<string>).has(p) && root.name.localName === 'sld'
    ? pptxTransitionSlots(root as OoxmlXmlElement, p).map(({ parent }: { parent: Node }) => parent) : []);
  const picturePairs = new WeakSet<Node>();
  function content(source: Node, chart = false) {
    for (const { remove, summary } of drawingPartSites(source, chart)) {
      if (summary.kind !== 'contentPart') continue;
      const container = remove.name.namespaceUri === mc ? elements(remove) : [remove];
      for (const branch of container) {
        const related = (child: Node) => child.name.namespaceUri === summary.uri
          && ['contentPart', 'nvContentPartPr', 'cNvPr', 'cNvContentPartPr', 'xfrm'].includes(child.name.localName);
        if (!native(branch, related)) continue;
        own(branch);
        visitOoxmlElements(branch, (child: Node) => { if (related(child)) own(child); });
      }
    }
  }
  if (p === ns.chart || p === ns.strictChart) content(root, true);
  visitOoxmlElements(document, (node: Node) => {
    const { namespaceUri: uri, localName: kind } = node.name;
    if ((presentation as ReadonlySet<string>).has(uri)) {
      if (kind === 'cNvPr') own(drawingMarker(node, uri === ns.presentationml ? ns.drawingml : ns.strictDrawingml));
      if (!['sp', 'graphicFrame', 'pic', 'cxnSp', 'grpSp'].includes(kind)) return;
      if (kind === 'pic') {
        const fill = childOoxmlElements(node, p, 'blipFill')[0];
        if (fill) for (const child of elements(fill as Node)) {
          if (child.name.namespaceUri === mc) picturePairs.add(child);
          if (child.name.namespaceUri === a && child.name.localName === 'blip')
            for (const pair of childOoxmlElements(child, mc, 'AlternateContent')) picturePairs.add(pair as Node);
        }
      }
      for (const { rule, marker, kind } of extensionSites(node)) {
        if (kind === 'signatureLine') {
          const legacy = marker.attributes.find(a => a.name.localName === 'id' && a.name.namespaceUri === 'http://schemas.microsoft.com/office/thememl/2012/main');
          if (legacy) { own(legacy); own(marker); }
        } else if (rule.removable || rule.active) {
          own(marker);
          if (kind === 'lineSketchStyleProps') visitOoxmlElements(marker, (child: Node) => {
            if (child.name.namespaceUri === rule.ns && ['type', 'lineSketchFreehand', 'lineSketchCurved', 'lineSketchScribble', 'seed'].includes(child.name.localName)) own(child);
          });
        }
      }
    } else if ((drawing as ReadonlySet<string>).has(uri) && (kind === 'tr' || kind === 'gridCol')) {
      readPptxTableTrack(node, kind === 'tr' ? 'row' : 'column', own);
    } else if ((drawing as ReadonlySet<string>).has(uri) && kind === 'graphicData') {
      content(node);
    } else if (uri === mc && kind === 'AlternateContent') {
      const info = choices.get(node);
      if (!info) return;
      let index = 0;
      for (const branch of elements(node)) {
        if (branch.name.namespaceUri !== mc) continue;
        const needs = branch.name.localName === 'Choice' && info.choices[index++]?.requires;
        if (transitions.has(branch) && elements(branch).length === 1 && native(branch)
          && (branch.name.localName === 'Fallback' || needs && needs.length && needs.every(requirement =>
            requirement.namespace && supported.has(requirement.namespace)))) own(branch);
      }
      if (info.choices.length !== 1 || elements(node).length !== 2) return;
      const required = itemAt(info.choices, 0).requires.map(item => item.namespace);
      const [choice, fallback] = elements(node);
      if (!choice || !fallback || choice.name.localName !== 'Choice' || fallback.name.localName !== 'Fallback') return;
      const [selected] = elements(choice), [preview] = elements(fallback);
      if (!selected || !preview || elements(choice).length !== 1 || elements(fallback).length !== 1) return;
      if (selected.name.namespaceUri === p && selected.name.localName === 'timing'
        && isGeneratedTimingCarrier(node,choice,selected)) own(fallback);
      if (info.selected === 'fallback') {
        const pair = pairedModelBranch(node);
        const previewShapeId = preview.name.namespaceUri === p && shapeIdentity(preview as OoxmlXmlElement);
        if (previewShapeId) result.set(choice, { previewShapeId });
        if (pair && required.length === 1 && required[0] === pair.model.name.namespaceUri) {
          const marker = drawingMarker(directShapeIdentity(pair.frame as OoxmlXmlElement), a);
          const { seen, complete, animation: { poster, clip } } = modelSites(pair.model, a);
          const extensions = new Set<object>();
          for (const payload of [marker, poster, clip]) if (payload) extensions.add(payload);
          if (complete && native(choice, child => child === marker || seen.has(child), extensions)) own(choice);
        }
        if (matchedAlternative(info, node)) {
          // The drawing writer removes a complete, verified preview pair.
          // Unknown children inside the inactive branch still block that edit.
          const zoom = parsePptxZoom(selected);
          if (native(choice, child => {
            if (child === selected) return true;
            if (!zoom?.items.length) return false;
            const { namespaceUri, localName } = child.name;
            if (namespaceUri === selected.name.namespaceUri)
              return [selected.name.localName + 'Obj', 'zmPr', 'fixedLayout', 'gridLayout'].includes(localName);
            return namespaceUri === 'http://schemas.microsoft.com/office/powerpoint/2016/6/main'
              && ['blipFill', 'spPr'].includes(localName);
          })) own(choice);
        }
      } else if (info.selected === 0 && required.length === 1 && required[0] === ns.drawing2010
        && picturePairs.has(node) && selected.name.namespaceUri === a && preview.name.namespaceUri === a
        && selected.name.localName === preview.name.localName && ['blip','lum'].includes(selected.name.localName)
        && native(fallback)) {
        own(fallback);
      } else if (info.selected === 0 && required.length === 1 && selected.name.namespaceUri === p
        && preview.name.namespaceUri === p && shapeIdentity(selected as OoxmlXmlElement) && shapeIdentity(selected as OoxmlXmlElement) === shapeIdentity(preview as OoxmlXmlElement)
        && native(fallback)) {
        if (required[0] === ns.powerpoint2010 && selected.name.localName === 'contentPart'
          && ['pic', 'sp'].includes(preview.name.localName)) own(fallback);
        if (required[0] === ns.drawing2010 && selected.name.localName === 'sp' && preview.name.localName === 'sp') {
          // The drawing writer retires the complete paired shape, including
          // multi-equation drawings that do not have a single editable slot.
          const body = childOoxmlElements(selected, p, 'txBody')[0];
          if (body && (childOoxmlElements(body, a, 'p') as Node[]).some((paragraph: Node) =>
            childOoxmlElements(paragraph).some(pptxOfficeMathRoot))) own(fallback);
        }
      }
    }
  });
  return result;
}
