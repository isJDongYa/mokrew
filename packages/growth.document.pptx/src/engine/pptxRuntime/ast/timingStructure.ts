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
import { optionalField } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { effectivePptxSlideTransition } from './transitionMarkup.js';
import { effectivePptxTimingAttributes, type PptxTimingValues } from './timingDefaults.js';
import { pptxTimingChildTypes } from './timingSchema.js';

type XmlName = { qualifiedName: string; namespaceUri: string; localName: string };
type XmlElement = { kind: 'element'; name: XmlName; attributes: { name: XmlName; value: string }[]; children: XmlNode[] };
type XmlNode = XmlElement | { kind: string; value?: string };
type TimingNode = {
  kind: string;
  name: XmlName;
  parentType?: string;
  partPath: string;
  path: string;
  effectiveAttributes?: PptxTimingValues;
  attributes: readonly { name: XmlName; value: string }[];
  text?: string;
  children: readonly TimingNode[];
};
type TimingRequest = { query?: unknown; offset?: unknown };
const roots: Readonly<Record<string, string>> = { timing: 'CT_SlideTiming', transition: 'CT_SlideTransition' };
const presentationNamespaces = new Set<string>([OOXML_NAMESPACE.presentationml, OOXML_NAMESPACE.strictPresentationml]);
const drawingNamespaces = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const drawingChildren: Readonly<Record<string, Readonly<Record<string, string>>>> = {
  'a:CT_AnimationElementChoice': { dgm: 'a:CT_AnimationDgmElement', chart: 'a:CT_AnimationChartElement' },
  'a:CT_AnimationGraphicalObjectBuildProperties': {
    bldDgm: 'a:CT_AnimationDgmBuildProperties', bldChart: 'a:CT_AnimationChartBuildProperties',
  },
  'a:CT_Color': {
    scrgbClr: 'a:CT_ScRgbColor', srgbClr: 'a:CT_SRgbColor', hslClr: 'a:CT_HslColor',
    sysClr: 'a:CT_SystemColor', schemeClr: 'a:CT_SchemeColor', prstClr: 'a:CT_PresetColor',
  },
};

export type TimingSlide = {
  readonly partPath: string;
  readonly timingPrefix?: string;
  readonly activeTiming?: import('../presentationTypes.js').PresentationSlide['activeTiming'];
  readonly transitionMarkup?: import('./transitionMarkup.js').TransitionMarkup;
};

export function describePptxTimingRoots(rootName: XmlName, source: readonly XmlNode[], partPath: string): readonly TimingNode[] {
  if (rootName.localName !== 'sld' || !presentationNamespaces.has(rootName.namespaceUri)) {
    throw new Error('The PPTX timing part is not a PresentationML slide: ' + partPath);
  }
  const namespace = rootName.namespaceUri;
  return perNamePath(source, '/' + rootName.qualifiedName).flatMap(({ node, path }) =>
    node.name.namespaceUri === namespace && Object.hasOwn(roots, node.name.localName)
      ? [parseTimingNode(node, roots[node.name.localName] ?? 'extension', undefined, namespace, partPath, path)] : [],
  );
}

export function pptxTimingRecords(slide: TimingSlide, query?: unknown): readonly Omit<TimingNode, 'children'>[] {
  const transition: XmlElement | undefined = effectivePptxSlideTransition(slide.transitionMarkup);
  const timing = slide.activeTiming;
  const namespace = (transition ?? timing)?.name.namespaceUri;
  if (!namespace) return [];
  const prefix = slide.timingPrefix ?? 'p';
  const rootName = slide.transitionMarkup?.rootName
    ?? { qualifiedName: prefix ? prefix + ':sld' : 'sld', localName: 'sld', namespaceUri: namespace };
  const roots = describePptxTimingRoots(rootName, [transition, timing].filter(isPresent), slide.partPath);
  const rows: Omit<TimingNode, 'children'>[] = [];
  const term = typeof query === 'string' ? query.trim().slice(0, 512).toLowerCase() : '';
  const visit = ({ children, ...node }: TimingNode) => {
    if (!term || node.name.qualifiedName.toLowerCase().includes(term) || node.kind.toLowerCase().includes(term)
      || node.path.toLowerCase().includes(term) || node.parentType?.toLowerCase().includes(term)) rows.push(node);
    for (const child of children) visit(child);
  };
  for (const root of roots) visit(root);
  return rows;
}

export function inspectPptxTimingAst(slide: TimingSlide, request: TimingRequest) {
  const matches = pptxTimingRecords(slide, request.query);
  const pageSize = 50;
  const requested = typeof request.offset === 'number' && Number.isSafeInteger(request.offset) ? request.offset : 0;
  const lastPage = Math.max(0, Math.floor((matches.length - 1) / pageSize) * pageSize);
  const offset = Math.min(lastPage, Math.max(0, Math.floor(requested / pageSize) * pageSize));
  return { partPath: slide.partPath, offset, pageSize, total: matches.length, rows: matches.slice(offset, offset + pageSize) };
}

function parseTimingNode(node: XmlElement, nativeType: string, parentType: string | undefined,
  namespace: string, partPath: string, path: string): TimingNode {
  const children = perNamePath(node.children, path).map(({ node: child, path: childPath }) => {
    const name = child.name;
    const table = name.namespaceUri === namespace ? pptxTimingChildTypes
      : drawingNamespaces.has(name.namespaceUri) ? drawingChildren : undefined;
    const childTypes = table && Object.hasOwn(table, nativeType) ? table[nativeType] : undefined;
    const childType = childTypes && Object.hasOwn(childTypes, name.localName)
      ? childTypes[name.localName]
      : name.namespaceUri === OOXML_NAMESPACE.powerpoint2015Morph && name.localName === 'morph' && nativeType === 'CT_SlideTransition'
        ? 'CT_MorphTransition' : 'extension';
    return parseTimingNode(child, childType ?? 'extension', nativeType, namespace, partPath, childPath);
  });
  const text = node.children.flatMap(child => !isElement(child) && (child.kind === 'text' || child.kind === 'cdata')
    ? [child.value ?? ''] : []).join('');
  const effectiveAttributes = effectivePptxTimingAttributes(nativeType, node.attributes);
  return {
    ...(effectiveAttributes ? { effectiveAttributes } : {}),
    kind: nativeType, name: node.name, ...optionalField('parentType', parentType), partPath, path, children,
    attributes: node.attributes.filter(({ name }) => name.namespaceUri !== OOXML_NAMESPACE.xmlns),
    ...(text.trim() ? { text } : {}),
  };
}

function perNamePath(elements: readonly XmlNode[], parentPath: string) {
  const counts = new Map<string, number>();
  return elements.filter(isElement).map(node => {
    const key = '{' + node.name.namespaceUri + '}' + node.name.localName;
    const occurrence = (counts.get(key) ?? 0) + 1;
    counts.set(key, occurrence);
    return { node, path: parentPath + '/' + node.name.qualifiedName + '[' + occurrence + ']' };
  });
}

function isPresent(node: XmlElement | undefined): node is XmlElement {
  return node !== undefined;
}

function isElement(node: XmlNode): node is XmlElement {
  return node.kind === 'element';
}
